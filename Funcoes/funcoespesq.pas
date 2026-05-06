unit funcoespesq;

interface


uses

  Windows,  Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, DBCtrls,DB,  ExtCtrls,  Mask, ComCtrls;//, funcoesFiltro;
                       //
type                                // DBTables,     funcoes,

  TListFin = record
    List : TList;
    sdo  : double;
    deb  : double;
    cre  : double;
  end;

  TAcao = record
     Quant  : double;
     Valor  : double;
     CodSer : string;
  end;

  TModelo = record
     Acoes : array of TAcao;
     Modelo : string;
     TamAcoes : Integer;
     Quant  : double;
     Valor  : double;
  end;

  TSetor = record
     Modelos : array of TModelo;
     setor : string;
     TamMod : integer;
     Quant  : double;
     Valor  : double;
  end;

  TGeral = record
     VetSetores : array of TSetor;
  end;



  XModelo = record
     Acoes : array of TAcao;
     Modelo : string;
     TamAcoes : Integer;
     Quant  : double;
     Valor  : double;
  end;

  XCentro = record
     Modelos : array of XModelo;
     Centro : string;
     TamMod : integer;
     Quant  : double;
     Valor  : double;
  end;


  XSetor = record
     Centros : array of XCentro;
     Setor : string;
     TamCentro : integer;
     Quant  : double;
     Valor  : double;
  end;

  XGeral = record
     VetSetores : array of XSetor;
  end;







  // dados para o razao
  TRegRazao = class(Tobject)
     data : TDateTime;
     titular : string;
     doc     : string;
     valor : double;
  end;


{  function QueryCtaCentro(data1,data2:TDateTime;tsetor,tcentro,tnum,tcodser,ttipo:string):double;
  function QueryTrabalho(data1,data2:TDateTime;tsetor,tcentro,tnum,tcodser,tcampo:string):double;
  function QueryInsumos(data1,data2:TDateTime;tsetor,tcentro,tnum,tcodser,ttipo:string):double;
  function QueryContabil(data1,data2:TDateTime;Lista:TStrings):double;

  function CondicaoValida(tsubvalor,tvalor:string):Boolean;
  function CondicaoFinValida(tsubvalor,tvalor:string):Boolean;
  function ListaContabil(tipomov:string;data1,data2:TDateTime;Lista:Tstrings):TListFin;

  function VlrQueryGeral(data1,data2:TDateTime;tsetor,tcentro:string;Lista:TStrings):double;
  procedure QueryGeral(var QRGeral:TQuery; data1,data2:TDateTime;tsetor,tcentro:string;Lista:TStrings);

  function ListaParc(tipomov:string;Data1,Data2:TDateTime;Lista:Tstrings):TListFin;

  function CargaTrabalho(Data2:TDateTime;IncluiServ:Boolean;Ini_Periodo:TDateTime):TGeral;
  function PrevCargaTrabalho(Data2:TDateTime;IncluiServ:Boolean;Ini_Periodo:TDateTime):TGeral;
  function Setor_Gleba_CargaTrabalho(Data2:TDateTime;IncluiServ:Boolean;Ini_Periodo:TDateTime):XGeral;

  function RazaoQueryContabil(data2:TDateTime;Lista:Tstrings):TList;
  function RazaoQueryCtaCentro(data2:TDateTime;tsetor,tcentro,tnum,tcodser,ttipo:string):TList;
//  function RazaoQueryTrabalho(Data2:TDateTime;tsetor,tnum,tcodser,nomecampo:string):TList;
  function PegFornecedor(temissor:string):string;

  // para montagem da query no movfim
  procedure MonteQuery( var QRPesq:TQuery; tdado, tnomecampo :string);
  procedure MonteEspecialQuery( var QRPesq:TQuery; tdado,tcampo1,tcampo2:string);
  function PegSubCampos(tcampo:string):TStrings;
  function ListaPrevPreco(tsetor,tgleba:string;Data1,Data2:TDateTime;tarq:integer):TList;
  function ListaPrevPrg(tsetor,tgleba:string;Data1,Data2:TDateTime;tarq:integer):TList;
  function EListaPrevPrg(tnum,tchave,tcodser,tipo,DBCR,Setor,Gleba:string;Data1,Data2:TDateTime;tarq:integer;campoPrincipal:string):TList;
  function EListaPrevPreco(tnum,tchave,tcodser,tipo,DBCR,Setor,Gleba:string;Data1,Data2:TDateTime;tarq:integer):TList;



 }



  //



implementation
//uses dmtrabalho;





{function QueryCtaCentro(data1,data2:TDateTime;tsetor,tcentro,tnum,tcodser,ttipo:string):double;
var
 ticodser : integer;
begin
result := 0;

if ttipo <> '' then
begin
   ticodser := strtoint(ttipo)
end
else
   ticodser := 0;

with DmTrab.tblCtaCentro do
begin
   if active = false then  active := true;
   IndexDefs.Update;

   IndexName := 'ICTAC2';
   SetKey;
   FieldbyName('DATA').AsDateTime := Data1;
   GoToNearest;
   while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= data1) and
       (FieldbyName('DATA').AsDateTime <= data2)
   do
   begin
   if (tcentro <> '')  and (tcentro <> FieldByName('CENTRO').AsString) then
   begin
      next;
      continue;
   end;
   if FieldByName('ICODSER').AsInteger = ticodser then
   begin
     if (tsetor <> '')  and (tsetor <> FieldByName('SETOR').AsString) then
        next
     else
     begin
        if (tnum <> '')  and (tnum <> FieldByName('NUM_MOD').AsString) then
            next
        else
        begin
           if (tcodser <> '')  and (tcodser <> FieldByName('CODSER').AsString) then
              next
           else
           begin
             Result := Result + FieldByName('VALOR').AsFloat;
             Next;
           end;
        end;

     end;

   end
   else
     Next;
   end;
 end;
end;


function QueryTrabalho(data1,data2:TDateTime;tsetor,tcentro,tnum,tcodser,tcampo:string):double;
var
ttipo : integer;
begin
ttipo := 1;  // maodeobra
result := 0;

with DmTrab.tblCltFolha do
begin
  if active = false then  active := true;
  IndexDefs.Update;
  IndexName := 'ICLOF1';
  SetKey;
  FieldbyName('DATA').AsDateTime := Data1;
  FieldbyName('CENTRO').AsString := tcentro;
  GoToNearest;
  while not(Eof = true)  and
     (FieldbyName('DATA').AsDateTime >= data1) and
      (FieldbyName('DATA').AsDateTime <= data2)
  do
  begin
    if (tcentro <> '') and (tcentro <> FieldbyName('CENTRO').asString) then
        break;
    if (tsetor <> '') and (tsetor <> FieldbyName('SETOR').asString) then
    begin
       next;
       continue;
    end;
    if (tnum <> '')  and (tnum <> FieldByName('NUM_MOD').AsString) then
       next
    else
    begin
       if (tcodser <> '')  and (tcodser <> FieldByName('CODSER').AsString) then
          next
       else
       begin
          Result := Result +
              ( FieldByName('SALARIO').AsFloat + FieldByName('GRATIF').AsFloat +FieldByName('VLR_HXA').AsFloat + FieldByName('VLR_HXS').AsFloat +
            FieldByName('VLR_HXN').AsFloat + FieldByName('FERIAS').AsFloat +
            FieldByName('FGTS_FE').AsFloat + FieldByName('FGTS').AsFloat +
            FieldByName('DECIMO').AsFloat + FieldByName('FGTS_DEC').AsFloat +
            FieldByName('EDUC').AsFloat + FieldByName('TERC').AsFloat);

          Next;
       end;
    end;
  end;
end;

with DmTrab.tblParcMov do
begin
  if active = false then  active := true;
  IndexDefs.Update;

  IndexName := 'IMPAR2';
  SetKey;
  FieldbyName('DATA').AsDateTime := Data1;
  FieldbyName('GLEBA').AsString := tcentro;
  FieldbyName('NUM_MOD').AsString := '';
  FieldbyName('TIPO').AsString := '';
  FieldbyName('PROD').AsString := '';
  FieldbyName('CODSER').AsString := '';
  GoToNearest;
  while not(Eof = true)  and
     (FieldbyName('DATA').AsDateTime >= data1) and
      (FieldbyName('DATA').AsDateTime <= data2)
  do
  begin
  if (tcentro <> '') and (tcentro <> FieldbyName('GLEBA').asString) then
     break;
  if (tsetor <> '') and (tsetor <> FieldbyName('SETOR').asString) then
    begin
       next;
       continue;
    end;
    if (tnum <> '')  and (tnum <> FieldByName('NUM_MOD').AsString) then
       next
    else
    begin
       if (tcodser <> '')  and (tcodser <> FieldByName('CODSER').AsString) then
          next
       else
       begin
          Result := Result + FieldByName('BBVALOR').AsFloat;
          Next;
       end;
    end;
  end;
end;


with DmTrab.tblCoopMov do
begin
  if active = false then  active := true;
  IndexDefs.Update;
  IndexName := 'IMCOO1';
  SetKey;
  FieldbyName('DATA').AsDateTime := Data1;
  FieldbyName('GLEBA').AsString := tcentro;
  GoToNearest;
  while not(Eof = true)  and
     (FieldbyName('DATA').AsDateTime >= data1) and
      (FieldbyName('DATA').AsDateTime <= data2)
  do
  begin
  if (tcentro <> '') and (tcentro <> FieldbyName('GLEBA').asString) then
     break;
  if (tsetor <> '') and (tsetor <> FieldbyName('SETOR').asString) then
    begin
       next;
       continue;
    end;
    if (tnum <> '')  and (tnum <> FieldByName('NUM_MOD').AsString) then
       next
    else
    begin
       if (tcodser <> '')  and (tcodser <> FieldByName('CODSER').AsString) then
          next
       else
       begin
          Result := Result + FieldByName('BVALOR').AsFloat;
          Next;
       end;
    end;
  end;
end;



with DmTrab.tblCtaCentro do
begin
   if active = false then  active := true;
   IndexDefs.Update;

   IndexName := 'ICTAC2';
   SetKey;
   FieldbyName('DATA').AsDateTime := Data1;
   GoToNearest;
   while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= data1) and
       (FieldbyName('DATA').AsDateTime <= data2)
   do
   begin
   if (tcentro <> '')  and (tcentro <> FieldByName('GLEBA').AsString) then
   begin
      next;
      continue;
   end;
   if FieldByName('ICODSER').AsInteger = ttipo then
   begin

     if (tsetor <> '')  and (tsetor <> FieldByName('SETOR').AsString) then
        next
     else
     begin
        if (tnum <> '')  and (tnum <> FieldByName('NUM_MOD').AsString) then
            next
        else
        begin
           if (tcodser <> '')  and (tcodser <> FieldByName('CODSER').AsString) then
              next
           else
           begin
             Result := Result + FieldByName('VALOR').AsFloat;
             Next;
           end;
        end;

     end;

   end
   else
     Next;
   end;
end;

end;

function QueryInsumos(data1,data2:TDateTime;tsetor,tcentro,tnum,tcodser,ttipo:string):double;

begin

result := 0;
with dmTrab.QrInsumos do
begin
 Close;
 params.clear;
 Params.CreateParam(ftDate,'PDATA1',ptunKnown);
 Params.CreateParam(ftDate,'PDATA2',ptunKnown);
 if tsetor <> '' then Params.CreateParam(ftString,'PSETOR',ptunKnown);
 if tcentro <> '' then Params.CreateParam(ftString,'PCENTRO',ptunKnown);
 if tnum <> '' then Params.CreateParam(ftString,'PNUM_MOD',ptunKnown);
 if tcodser <> '' then Params.CreateParam(ftString,'PCODSER',ptunKnown);
 With SQL do
 begin
    Clear;
    Add('SELECT  SUM(VALOR) as QrValor, SUM(QUANT) as QrQuant FROM MovEst ');
    Add(' where ');
    Add(' ( DATA BETWEEN :PDATA1 and :PDATA2)');
   Add(' and ( TIPO = ''S'' )');
   Add(' and ( TIPO2 is NULL )');
    if (tsetor <> '') then
       Add(' and (:PSETOR = SETOR)');
    if (tcentro <> '') then
       Add(' and (:PCENTRO = GLEBA)');
   if (tnum <> '')  then
     Add(' and (:PNUM_MOD = NUM_MOD)');
    if (tcodser <> '') then
       Add(' and (:PCODSER = CODSER)');
 end;
  ParambyName('PData1').AsDateTime := Data1;
  ParambyName('PData2').AsDateTime := Data2;
  if (tsetor <> '') then
     ParambyName('PSetor').AsString := tsetor;
  if (tcentro <> '') then
     ParambyName('PCentro').AsString := tcentro;
  if (tnum <> '') then
      ParambyName('PNum_MOd').AsString := tnum;
  if (tcodser <> '')then
     ParambyName('PCODSER').AsString := tcodser;
  open;
  result := FieldbyName('QrValor').asFloat;
  close;

end;
end;






function QueryContabil(data1,data2:TDateTime;Lista:Tstrings):double;
var
tfin,tcontfin, tdeb,tcre,tcont,thist,ttit : string;
tipofinanc : boolean;
//VetSetores : array of TSetor;
begin
result := 0;

tfin := PegLista(Lista,'TIPO');
tdeb := PegLista(Lista,'DEB');
tcre := PegLista(Lista,'CRE');
tCont := PegLista(Lista,'CONTA');
tContFin := PegLista(Lista,'CTAFIN');
tHist   := PegLista(Lista,'HIST');
ttit := PegLista(Lista,'TIT');

tipofinanc := false;
if tfin = 'Ambos' then tfin := '';
if tfin <> '' then
   if tfin = 'Finan' then tipofinanc := true;

with DmTrab.tblMovfin do
begin
   if active = false then  active := true;
   IndexDefs.Update;

   IndexName := 'IMOV1';
   SetKey;
   FieldbyName('DATA').AsDateTime := Data1;
   GoToNearest;
   while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= data1) and
       (FieldbyName('DATA').AsDateTime <= data2)
   do
   begin
     if (tfin <> '') and (FieldByName('TP_FIN').AsBoolean <> tipofinanc) then
     begin
        Next;
        Continue;
     end;
     if (ttit <> '') and (not CondicaoValida(ttit,FieldByName('FORN').AsString)) then
     begin
        Next;
        Continue;
     end;
     if (thist <> '') and (not CondicaoValida(thist,FieldByName('HIST').AsString)) then
     begin
        Next;
        Continue;
     end;

     if (tdeb <> '') and (not CondicaoValida(tdeb,FieldByName('DEBITO').AsString)) then
     begin
        Next;
        Continue;
     end;

     if (tcre <> '') and (not CondicaoValida(tcre,FieldByName('CREDITO').AsString)) then
     begin
        Next;
        Continue;
     end;
     if (tCont <> '') and (not CondicaoValida(tcont,FieldByName('CREDITO').AsString))
        and (not CondicaoValida(tcont,FieldByName('DEBITO').AsString)) then
     begin
        Next;
        Continue;
     end;
     if (tContFin <> '') and (not CondicaoFinValida(tcontFin,FieldByName('CREDITO').AsString))
        and (not CondicaoFinValida(tcontFin,FieldByName('DEBITO').AsString)) then
     begin
        Next;
        Continue;
     end;

     Result := Result + FieldByName('VALOR').AsFloat;
     Next;
   end;
end;
end;

function CondicaoValida(tsubvalor,tvalor:string):Boolean;
var
 vetSub : TStrings;
 ind : integer;
begin
 result := false;
 vetSub := TStringList.Create;
 ind := pos('/',tsubvalor);
 while (ind <> 0) do
 begin
    VetSub.add(copy(tsubvalor,1,(ind-1)) );
    delete(tsubvalor,1,ind);
    ind := pos('/',tsubvalor);
 end;
 if tsubvalor <> '' then
    VetSub.add(tsubvalor);
 for ind := 0 to (vetSub.Count - 1) do
   if pos(VetSub.Strings[ind],tvalor) <> 0 then
   begin
      result := true;
      break;
   end;
vetSub.Free;
end;

function CondicaoFinValida(tsubvalor,tvalor:string):Boolean;
var
 vetSub : TStrings;
 ind : integer;
begin
 result := false;
 vetSub := TStringList.Create;
 ind := pos('/',tsubvalor);
 while (ind <> 0) do
 begin
    VetSub.add(copy(tsubvalor,1,(ind-1)) );
    delete(tsubvalor,1,ind);
    ind := pos('/',tsubvalor);
 end;
 if tsubvalor <> '' then
    VetSub.add(tsubvalor);
 for ind := 0 to (vetSub.Count - 1) do
   if VetSub.Strings[ind] =  copy(tvalor,1,2) then
   begin
      result := true;
      break;
   end;

vetSub.Free;
end;



function ListaContabil(tipomov:string;Data1,Data2:TDateTime;Lista:Tstrings):TListFin;
var
Ano,Mes,Dia : word;
tfin,tcontfin, tdeb,tcre,tcont,thist,ttit : string;
tipofinanc : boolean;

//VetSetores : array of TSetor;
begin
Result.List := TList.Create;
Result.List.Clear;
Result.sdo := 0;
Result.deb := 0;
Result.cre := 0;

if Data2 = 0 then
   Data2 := Data1;
if Data1 = 0 then exit;


tfin := PegLista(Lista,'TIPO');
tdeb := PegLista(Lista,'DEB');
tcre := PegLista(Lista,'CRE');
tCont := PegLista(Lista,'CONTA');
tContFin := PegLista(Lista,'CTAFIN');
tHist   := PegLista(Lista,'HIST');
ttit := PegLista(Lista,'TIT');

tipofinanc := false;
if uppercase(tfin) = 'AMBOS' then tfin := '';
if tfin <> '' then
   if uppercase(tfin) = 'FINAN' then tipofinanc := true;

with DmTrab.tblMovfin do
begin
   if active = false then  active := true;
   IndexDefs.Update;

   IndexName := 'IMOV1';
   SetKey;
   FieldbyName('DATA').AsDateTime := Data1;
   GoToNearest;
   while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= data1) and
       (FieldbyName('DATA').AsDateTime <= data2)
   do
   begin

     if (tfin <> '') and (FieldByName('TP_FIN').AsBoolean <> tipofinanc) then
     begin
        Next;
        Continue;
     end;
     if (tipofinanc = true) then // ambos
     begin
        if FieldByName('TIPO').asString <> tipomov then
        begin
           Next;
           Continue;
        end;
     end;
     if (ttit <> '') and (not CondicaoValida(ttit,FieldByName('FORN').AsString)) then
     begin
        Next;
        Continue;
     end;
     if (thist <> '') and (not CondicaoValida(thist,FieldByName('HIST').AsString)) then
     begin
        Next;
        Continue;
     end;

     if (tdeb <> '') and (not CondicaoValida(tdeb,FieldByName('DEBITO').AsString)) then
     begin
        Next;
        Continue;
     end;

     if (tcre <> '') and (not CondicaoValida(tcre,FieldByName('CREDITO').AsString)) then
     begin
        Next;
        Continue;
     end;
     if (tCont <> '') and (not CondicaoValida(tcont,FieldByName('CREDITO').AsString))
        and (not CondicaoValida(tcont,FieldByName('DEBITO').AsString)) then
     begin
        Next;
        Continue;
     end;
     if (tContFin <> '') and (not CondicaoFinValida(tcontFin,FieldByName('CREDITO').AsString))
        and (not CondicaoFinValida(tcontFin,FieldByName('DEBITO').AsString)) then
     begin
        Next;
        Continue;
     end;

     Result.List.Add(pointer(Recno));
     if tipofinanc = true then
        Result.sdo := Result.sdo + FieldByName('VALOR').AsFloat
     else
     begin
        if (FieldByName('CREDITO').AsString <> '') and (length(FieldByName('CREDITO').AsString) > 2 ) then
           Result.cre := Result.cre + FieldByName('VALOR').AsFloat;
        if (FieldByName('DEBITO').AsString <> '') and (length(FieldByName('DEBITO').AsString) > 2 ) then
            Result.deb := Result.deb + FieldByName('VALOR').AsFloat;
     end;
     Next;
   end;
end;
end;






function VlrQueryGeral(data1,data2:TDateTime;tsetor,tcentro:string;Lista:TStrings):double;
var
camposetor, tnum, tcampo,tcodser : string;
total : double;
begin

  total := 0;

  case strtoint(VlrDireto('TEMA',Lista.Strings[0])) of
     0 :

     begin
        // considere que todos sao praticas agricolas  servicos / servicos
        camposetor := PegLista(Lista,'SETOR');
        if camposetor = '' then
           camposetor := tsetor;
        tnum      := PegLista(Lista,'NUM');
        tcampo    := PegCampo(Lista);
        tcodser   := PegLista(Lista,'CODSER');
        total := total + QueryTrabalho(Data1,Data2,camposetor,tcentro,tnum,tcodser,tcampo);
     end;
     1 :
     begin
        tcampo     := PegCampo(Lista);
        camposetor := PegLista(Lista,'SETOR');
        if camposetor = '' then
           camposetor := tsetor;
        tnum       := PegLista(Lista,'NUM');
        tcodser    := PegLista(Lista,'CODSER');
        total := total + QueryInsumos(Data1,Data2,camposetor,tcentro,tnum,tcodser,tcampo);
      end;
    // else
    // if (VlrDireto('TEMA',Lista.Strings[0]) = '2') then // servicó
     2 :
     begin
        tcampo     := PegCampo(Lista);
        camposetor := PegLista(Lista,'SETOR');
        if camposetor = '' then
           camposetor := tsetor;
        tnum       := PegLista(Lista,'NUM');
        tcodser    := PegLista(Lista,'CODSER');
        total := total + QueryCtaCentro(Data1,Data2,camposetor,tcentro,tnum,tcodser,tcampo);
      end;
  //else
   //  if (VlrDireto('TEMA',Lista.Strings[0]) = '3') then // contabilidade
     3 :
     begin
        total := total + QueryContabil(Data1,Data2,Lista);
     end;
  end;

result := total;
end;

procedure QueryGeral(var QrGeral : TQuery ; data1,data2:TDateTime;tsetor,tcentro:string;Lista:TStrings);
var
camposetor, tnum, tcampo,tcodser : string;

begin
  QrGeral.Close;
  QrGeral.Sql.Clear;
  case strtoint(VlrDireto('TEMA',Lista.Strings[0])) of
     0 :

     begin
        // considere que todos sao praticas agricolas  servicos / servicos
        camposetor := PegLista(Lista,'SETOR');
        if camposetor = '' then
           camposetor := tsetor;
        tnum      := PegLista(Lista,'NUM');
        tcampo    := PegCampo(Lista);
        tcodser   := PegLista(Lista,'CODSER');

     end;
     1 :
     begin
        tcampo     := PegCampo(Lista);
        camposetor := PegLista(Lista,'SETOR');
        if camposetor <> '' then   tsetor := camposetor;
        tnum       := PegLista(Lista,'NUM');
        tcodser    := PegLista(Lista,'CODSER');

        with QrGeral do
        begin
         Close;
         params.clear;
         Params.CreateParam(ftDate,'PDATA1',ptunKnown);
         Params.CreateParam(ftDate,'PDATA2',ptunKnown);
         if tsetor <> '' then Params.CreateParam(ftString,'PSETOR',ptunKnown);
         if tcentro <> '' then Params.CreateParam(ftString,'PCENTRO',ptunKnown);
         if tnum <> '' then Params.CreateParam(ftString,'PNUM_MOD',ptunKnown);
         if tcodser <> '' then Params.CreateParam(ftString,'PCODSER',ptunKnown);
         with SQL do
         begin
            Clear;
             Add('SELECT  * FROM MovEst ');
             Add(' where ');
             Add(' ( DATA BETWEEN :PDATA1 and :PDATA2)');
             Add(' and ( TIPO = ''S'' )');
             Add(' and ( TIPO2 is NULL )');
             if (tsetor <> '') then
                 Add(' and (:PSETOR = SETOR)');
             if (tcentro <> '') then
                Add(' and (:PCENTRO = GLEBA)');
             if (tnum <> '')  then
                Add(' and (:PNUM_MOD = NUM_MOD)');
             if (tcodser <> '') then
                Add(' and (:PCODSER = CODSER)');
         end;
         ParambyName('PData1').AsDateTime := Data1;
         ParambyName('PData2').AsDateTime := Data2;
         if (tsetor <> '') then
             ParambyName('PSetor').AsString := tsetor;
         if (tcentro <> '') then
             ParambyName('PCentro').AsString := tcentro;
         if (tnum <> '') then
             ParambyName('PNum_MOd').AsString := tnum;
         if (tcodser <> '')then
             ParambyName('PCODSER').AsString := tcodser;
        end;
     end;

     2 :
     begin
        tcampo     := PegCampo(Lista);
        camposetor := PegLista(Lista,'SETOR');
        if camposetor = '' then
           camposetor := tsetor;
        tnum       := PegLista(Lista,'NUM');
        tcodser    := PegLista(Lista,'CODSER');

      end;

     3 :
     begin

     end;
  end;


end;


function ListaParc(tipomov:string;Data1,Data2:TDateTime;Lista:Tstrings):TListFin;
var
Ano,Mes,Dia : word;
tset,tcentro, thist, tparc : string;
//VetSetores : array of TSetor;
begin
Result.List := TList.Create;
Result.List.Clear;
Result.sdo := 0;
if Data2 = 0 then
   Data2 := Data1;
if Data1 = 0 then exit;


tset    := PegLista(Lista,'SETOR');
tcentro := PegLista(Lista,'CENTRO');
tHist   := PegLista(Lista,'HIST');
tparc   := PegLista(Lista,'PARC');

if tipomov = 'D' then
   with DmTrab.tblCusParc do
   begin
     if active = false then  active := true;
     IndexDefs.Update;
     IndexName := 'CPR1';

     SetKey;
     FieldbyName('DATA').AsDateTime := Data1;
     GoToNearest;
     while not(Eof = true)  and
        (FieldbyName('DATA').AsDateTime >= data1) and
        (FieldbyName('DATA').AsDateTime <= data2)
     do
     begin
       if (tparc <> '') and (not CondicaoValida(tparc,FieldByName('PARC').AsString)) then
       begin
         Next;
         Continue;
       end;
       if (thist <> '') and (not CondicaoValida(thist,FieldByName('HIST').AsString)) then
       begin
         Next;
         Continue;
       end;
       if (tset <> '') and (not CondicaoValida(tset,FieldByName('SETOR').AsString)) then
       begin
          Next;
          Continue;
       end;
       if (tcentro <> '') and (not CondicaoValida(tcentro,FieldByName('CENTRO').AsString)) then
       begin
         Next;
         Continue;
       end;
       Result.List.Add(pointer(Recno));
       Result.sdo := Result.sdo + FieldByName('VALOR').AsFloat;
       Next;
     end;
   end
else
  begin
  with DmTrab.tblRecParc do
   begin
     if active = false then  active := true;
     IndexDefs.Update;
     IndexName := 'RPR1';

     SetKey;
     FieldbyName('DATA').AsDateTime := Data1;
     GoToNearest;
     while not(Eof = true)  and
        (FieldbyName('DATA').AsDateTime >= data1) and
        (FieldbyName('DATA').AsDateTime <= data2)
     do
     begin
       if (tparc <> '') and (not CondicaoValida(tparc,FieldByName('PARC').AsString)) then
       begin
         Next;
         Continue;
       end;
       if (thist <> '') and (not CondicaoValida(thist,FieldByName('HIST').AsString)) then
       begin
         Next;
         Continue;
       end;
       if (tset <> '') and (not CondicaoValida(tset,FieldByName('SETOR').AsString)) then
       begin
          Next;
          Continue;
       end;
       if (tcentro <> '') and (not CondicaoValida(tcentro,FieldByName('CENTRO').AsString)) then
       begin
         Next;
         Continue;
       end;
       Result.List.Add(pointer(Recno));
       Result.sdo := Result.sdo + FieldByName('VALOR').AsFloat;
       Next;
     end;
   end;

  end;
end;



function CargaTrabalho(Data2:TDateTime;IncluiServ:Boolean;Ini_Periodo:TDateTime):TGeral;
var
Linhas,NumLinha, NumCol : Integer;
data1 : TDateTime;
Ano,Mes,Dia : word;
i,tamSet,indSet,indNum, indCod : Integer;
contServ : integer;
tcampo, tsetatual : string;
begin
if Ini_Periodo = 0 then
begin
  DecodeDate(Data2,Ano,Mes,Dia);
  Dia   := 1;
  Data1 := EncodeDate(Ano,Mes,Dia);
end
else
begin
  DecodeDate(Data2,Ano,Mes,Dia);
  Dia   := 1;
  Data2 := EncodeDate(Ano,Mes,Dia);
  Data2 := Data2 - 1;
  DecodeDate(Ini_periodo,Ano,Mes,Dia);
  Dia   := 1;
  Data1 := EncodeDate(Ano,Mes,Dia);
end;

Result.vetSetores := nil;
tamSet := 15;
SetLength(Result.VetSetores,tamSet);

with DmTrab.tblParcMov do
begin
  if active = false then  active := true;
  IndexDefs.Update;

  IndexName := 'IMPAR2';
  SetKey;
  FieldbyName('DATA').AsDateTime := Data1;
  FieldbyName('GLEBA').AsString := '';
  FieldbyName('NUM_MOD').AsString := '';
  FieldbyName('TIPO').AsString := '';
  FieldbyName('PROD').AsString := '';
  FieldbyName('CODSER').AsString := '';
  GoToNearest;
  while not(Eof = true)  and
     (FieldbyName('DATA').AsDateTime >= data1) and
      (FieldbyName('DATA').AsDateTime <= data2)
  do
  begin
  indset := -1;
  tsetatual := FieldByName('SETOR').AsString;
  if tsetatual = '' then
     tsetatual :=  SetorAtual(FieldByName('GLEBA').AsString);

  for i := 0 to high(Result.VetSetores) do
    if (Result.VetSetores[i].setor = tsetatual) or  //FieldByName('SETOR').AsString) or
       (Result.VetSetores[i].setor = '') then
    begin
      if (Result.VetSetores[i].setor = '') then
      begin
          Result.VetSetores[i].setor := tsetatual; //FieldByName('SETOR').AsString;
          if high(Result.VetSetores[i].Modelos) = -1 then
          begin
            Result.VetSetores[i].tamMod := 4;
            SetLength(Result.VetSetores[i].Modelos,Result.VetSetores[i].tamMod);
          end;
      end;
      indset := i;
      break;
    end;

    if indset = -1 then
    begin
     indSet := high(Result.VetSetores)+1;
     INC(TamSet,4);
     SetLength(Result.VetSetores,tamSet);
     Result.VetSetores[indSet].setor := tsetatual; //FieldByName('SETOR').AsString;
    end;



  indNum := -1;
  for i := 0 to high(Result.VetSetores[indSet].Modelos) do
    if (Result.VetSetores[indSet].Modelos[i].Modelo = FieldByName('NUM_MOD').AsString) or
       (Result.VetSetores[indSet].Modelos[i].Modelo = '') then
    begin
      if (Result.VetSetores[indSet].Modelos[i].Modelo = '') then
      begin
          Result.VetSetores[indSet].Modelos[i].Modelo := FieldByName('NUM_MOD').AsString;
          if high(Result.VetSetores[indSet].Modelos[i].Acoes) = -1 then
          begin
            Result.VetSetores[indSet].Modelos[i].tamAcoes := 4;
            SetLength(Result.VetSetores[indSet].Modelos[i].Acoes,Result.VetSetores[indSet].Modelos[i].tamAcoes);
          end;
      end;
      indNum := i;
      break;
    end;
  if indNum = -1 then
  begin
     indNum := high(Result.VetSetores[indSet].Modelos)+1;
     INC(Result.VetSetores[indSet].TamMod,4);
     SetLength(Result.VetSetores[indSet].Modelos,Result.VetSetores[indSet].TamMod);
     Result.VetSetores[indSet].Modelos[indNum].Modelo := FieldByName('NUM_MOD').AsString;
  end;


  indCod := -1;
  for i := 0 to high(Result.VetSetores[indSet].Modelos[indNum].Acoes) do
    if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer = FieldByName('CODSER').AsString) or
       (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
    begin
      if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
          Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  := FieldByName('CODSER').AsString;
      indCod := i;
      break;
    end;
  if indCod = -1 then
  begin
     indCod := high(Result.VetSetores[indSet].Modelos[indNum].Acoes)+1;
     INC(Result.VetSetores[indSet].Modelos[indNum].TamAcoes,4);
     SetLength(Result.VetSetores[indSet].Modelos[indNum].Acoes,
           Result.VetSetores[indSet].Modelos[indNum].TamAcoes);
     Result.VetSetores[indSet].Modelos[indNum].Acoes[indcod].CodSer  := FieldByName('CODSER').AsString;
  end;

  Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Quant :=
          Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Quant +
              FieldByName('QUANT').AsFloat;
    Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor :=
          Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor +
              FieldByName('BBVALOR').AsFloat;
  Next;
  end;
  if active = true then  active := false;
end;



with DmTrab.tblCoopMov do
begin
  if active = false then  active := true;
  IndexDefs.Update;
  IndexName := 'IMCOO1';
  SetKey;
  FieldbyName('DATA').AsDateTime := Data1;
  FieldbyName('GLEBA').AsString := '';
  GoToNearest;
  while not(Eof = true)  and
     (FieldbyName('DATA').AsDateTime >= data1) and
      (FieldbyName('DATA').AsDateTime <= data2)
  do
  begin
  tsetatual := FieldByName('SETOR').AsString;
  if tsetatual = '' then
     tsetatual :=  SetorAtual(FieldByName('GLEBA').AsString);

  indset := -1;
  for i := 0 to high(Result.VetSetores) do
    if (Result.VetSetores[i].setor = tsetatual) or //FieldByName('SETOR').AsString) or
       (Result.VetSetores[i].setor = '') then
    begin
      if (Result.VetSetores[i].setor = '') then
      begin
          Result.VetSetores[i].setor := tsetatual; //FieldByName('SETOR').AsString;
          if high(Result.VetSetores[i].Modelos) = -1 then
          begin
            Result.VetSetores[i].tamMod := 4;
            SetLength(Result.VetSetores[i].Modelos,Result.VetSetores[i].tamMod);
          end;
      end;
      indset := i;
      break;
    end;
  if indset = -1 then
  begin
     indSet := high(Result.VetSetores)+1;
     INC(TamSet,4);
     SetLength(Result.VetSetores,tamSet);
     Result.VetSetores[indSet].setor := FieldByName('SETOR').AsString;
  end;



  indNum := -1;
  for i := 0 to high(Result.VetSetores[indSet].Modelos) do
    if (Result.VetSetores[indSet].Modelos[i].Modelo = FieldByName('NUM_MOD').AsString) or
       (Result.VetSetores[indSet].Modelos[i].Modelo = '') then
    begin
      if (Result.VetSetores[indSet].Modelos[i].Modelo = '') then
      begin
          Result.VetSetores[indSet].Modelos[i].Modelo := FieldByName('NUM_MOD').AsString;
          if high(Result.VetSetores[indSet].Modelos[i].Acoes) = -1 then
          begin
            Result.VetSetores[indSet].Modelos[i].tamAcoes := 4;
            SetLength(Result.VetSetores[indSet].Modelos[i].Acoes,Result.VetSetores[indSet].Modelos[i].tamAcoes);
          end;
      end;
      indNum := i;
      break;
    end;
  if indNum = -1 then
  begin
     indNum := high(Result.VetSetores[indSet].Modelos)+1;
     INC(Result.VetSetores[indSet].TamMod,4);
     SetLength(Result.VetSetores[indSet].Modelos,Result.VetSetores[indSet].TamMod);
     Result.VetSetores[indSet].Modelos[indNum].Modelo := FieldByName('NUM_MOD').AsString;
  end;


  indCod := -1;
  for i := 0 to high(Result.VetSetores[indSet].Modelos[indNum].Acoes) do
    if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer = FieldByName('CODSER').AsString) or
       (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
    begin
      if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
          Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  := FieldByName('CODSER').AsString;
      indCod := i;
      break;
    end;
  if indCod = -1 then
  begin
     indCod := high(Result.VetSetores[indSet].Modelos[indNum].Acoes)+1;
     INC(Result.VetSetores[indSet].Modelos[indNum].TamAcoes,4);
     SetLength(Result.VetSetores[indSet].Modelos[indNum].Acoes,
           Result.VetSetores[indSet].Modelos[indNum].TamAcoes);
     Result.VetSetores[indSet].Modelos[indNum].Acoes[indcod].CodSer  := FieldByName('CODSER').AsString;
  end;

   Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Quant :=
          Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Quant +
              FieldByName('QUANT').AsFloat;
    Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor :=
          Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor +
              FieldByName('BVALOR').AsFloat;
  Next;
  end;
  if active = true then  active := false;
end;

with DmTrab.tblCltFolha do
begin
  if active = false then  active := true;
  IndexDefs.Update;
  IndexName := 'ICLOF1';
  SetKey;
  FieldbyName('DATA').AsDateTime := Data1;
  FieldbyName('CENTRO').AsString := '';
  GoToNearest;
  while not(Eof = true)  and
     (FieldbyName('DATA').AsDateTime >= data1) and
      (FieldbyName('DATA').AsDateTime <= data2)
  do
  begin
    tsetatual := FieldByName('SETOR').AsString;
    if tsetatual = '' then
      tsetatual :=  SetorAtual(FieldByName('CENTRO').AsString);

    indset := -1;
    for i := 0 to high(Result.VetSetores) do
       if (Result.VetSetores[i].setor = tsetatual) or //FieldByName('SETOR').AsString) or
            (Result.VetSetores[i].setor = '') then
       begin
          if (Result.VetSetores[i].setor = '') then
          begin
             Result.VetSetores[i].setor := tsetatual; //FieldByName('SETOR').AsString;
             if high(Result.VetSetores[i].Modelos) = -1 then
             begin
                Result.VetSetores[i].tamMod := 4;
                SetLength(Result.VetSetores[i].Modelos,Result.VetSetores[i].tamMod);
             end;
          end;
          indset := i;
          break;
       end;
       if indset = -1 then
       begin
          indSet := high(Result.VetSetores)+1;
          INC(TamSet,4);
          SetLength(Result.VetSetores,tamSet);
          Result.VetSetores[indSet].setor := FieldByName('SETOR').AsString;
       end;

       indNum := -1;
       for i := 0 to high(Result.VetSetores[indSet].Modelos) do
       if (Result.VetSetores[indSet].Modelos[i].Modelo = FieldByName('NUM_MOD').AsString) or
           (Result.VetSetores[indSet].Modelos[i].Modelo = '') then
       begin
         if (Result.VetSetores[indSet].Modelos[i].Modelo = '') then
         begin
            Result.VetSetores[indSet].Modelos[i].Modelo := FieldByName('NUM_MOD').AsString;
            if high(Result.VetSetores[indSet].Modelos[i].Acoes) = -1 then
            begin
              Result.VetSetores[indSet].Modelos[i].tamAcoes := 4;
              SetLength(Result.VetSetores[indSet].Modelos[i].Acoes,Result.VetSetores[indSet].Modelos[i].tamAcoes);
            end;
         end;
         indNum := i;
         break;
       end;

      if indNum = -1 then
      begin
         indNum := high(Result.VetSetores[indSet].Modelos)+1;
         INC(Result.VetSetores[indSet].TamMod,4);
         SetLength(Result.VetSetores[indSet].Modelos,Result.VetSetores[indSet].TamMod);
         Result.VetSetores[indSet].Modelos[indNum].Modelo := FieldByName('NUM_MOD').AsString;
      end;


      indCod := -1;
      for i := 0 to high(Result.VetSetores[indSet].Modelos[indNum].Acoes) do
      if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer = FieldByName('CODSER').AsString) or
         (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
      begin
        if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
            Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  := FieldByName('CODSER').AsString;
        indCod := i;
        break;
      end;
      if indCod = -1 then
      begin
        indCod := high(Result.VetSetores[indSet].Modelos[indNum].Acoes)+1;
        INC(Result.VetSetores[indSet].Modelos[indNum].TamAcoes,4);
        SetLength(Result.VetSetores[indSet].Modelos[indNum].Acoes,
             Result.VetSetores[indSet].Modelos[indNum].TamAcoes);
        Result.VetSetores[indSet].Modelos[indNum].Acoes[indcod].CodSer  := FieldByName('CODSER').AsString;
      end;

      Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Quant :=
          Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Quant +
              FieldByName('QUANT').AsFloat;
      Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor :=
          Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor +
         ( FieldByName('SALARIO').AsFloat + FieldByName('GRATIF').AsFloat+ FieldByName('VLR_HXA').AsFloat + FieldByName('VLR_HXS').AsFloat +
         FieldByName('VLR_HXN').AsFloat + FieldByName('FERIAS').AsFloat +
         FieldByName('FGTS_FE').AsFloat + FieldByName('FGTS').AsFloat +
         FieldByName('DECIMO').AsFloat + FieldByName('FGTS_DEC').AsFloat +
         FieldByName('EDUC').AsFloat + FieldByName('TERC').AsFloat);
    Next;
  end;
  if active = true then  active := false;
end;






if IncluiServ = false then exit;

with DmTrab.tblCtaCentro do
begin
   if active = false then  active := true;
   IndexDefs.Update;

   IndexName := 'ICTAC2';
   SetKey;
   FieldbyName('DATA').AsDateTime := Data1;
   GoToNearest;
   while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= data1) and
       (FieldbyName('DATA').AsDateTime <= data2)
   do
   begin
   if FieldByName('ICODSER').AsInteger = 1 then // maodeobra
   begin

     indset := -1;
     tsetatual := FieldByName('SETOR').AsString;

     for i := 0 to high(Result.VetSetores) do
       if (Result.VetSetores[i].setor = tsetatual) or //FieldByName('SETOR').AsString) or
          (Result.VetSetores[i].setor = '') then
       begin
          if (Result.VetSetores[i].setor = '') then
          begin
             Result.VetSetores[i].setor := tsetatual; //FieldByName('SETOR').AsString;
             if high(Result.VetSetores[i].Modelos) = -1 then
             begin
               Result.VetSetores[i].tamMod := 4;
               SetLength(Result.VetSetores[i].Modelos,Result.VetSetores[i].tamMod);
             end;
          end;
          indset := i;
          break;
       end;
       if indset = -1 then
       begin
         indSet := high(Result.VetSetores)+1;
         INC(TamSet,4);
         SetLength(Result.VetSetores,tamSet);
         Result.VetSetores[indSet].setor := FieldByName('SETOR').AsString;
       end;

       indNum := -1;
       for i := 0 to high(Result.VetSetores[indSet].Modelos) do
       if (Result.VetSetores[indSet].Modelos[i].Modelo = FieldByName('NUM_MOD').AsString) or
          (Result.VetSetores[indSet].Modelos[i].Modelo = '') then
       begin
          if (Result.VetSetores[indSet].Modelos[i].Modelo = '') then
          begin
             Result.VetSetores[indSet].Modelos[i].Modelo := FieldByName('NUM_MOD').AsString;
             if high(Result.VetSetores[indSet].Modelos[i].Acoes) = -1 then
             begin
               Result.VetSetores[indSet].Modelos[i].tamAcoes := 4;
               SetLength(Result.VetSetores[indSet].Modelos[i].Acoes,Result.VetSetores[indSet].Modelos[i].tamAcoes);
             end;
         end;
         indNum := i;
         break;
       end;
       if indNum = -1 then
       begin
         indNum := high(Result.VetSetores[indSet].Modelos)+1;
         INC(Result.VetSetores[indSet].TamMod,4);
          SetLength(Result.VetSetores[indSet].Modelos,Result.VetSetores[indSet].TamMod);
         Result.VetSetores[indSet].Modelos[indNum].Modelo := FieldByName('NUM_MOD').AsString;
       end;

       indCod := -1;
       for i := 0 to high(Result.VetSetores[indSet].Modelos[indNum].Acoes) do
          if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer = FieldByName('CODSER').AsString) or
             (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
          begin
          if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
              Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  := FieldByName('CODSER').AsString;
             indCod := i;
             break;
          end;
       if indCod = -1 then
       begin
          indCod := high(Result.VetSetores[indSet].Modelos[indNum].Acoes)+1;
          INC(Result.VetSetores[indSet].Modelos[indNum].TamAcoes,4);
          SetLength(Result.VetSetores[indSet].Modelos[indNum].Acoes,
            Result.VetSetores[indSet].Modelos[indNum].TamAcoes);
          Result.VetSetores[indSet].Modelos[indNum].Acoes[indcod].CodSer  := FieldByName('CODSER').AsString;
       end;

       Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor :=
          Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor +
              FieldByName('VALOR').AsFloat;
       Next;
   end
   else
     Next;

   end;
   if active = true then  active := false;
end;


end;


function PrevCargaTrabalho(Data2:TDateTime;IncluiServ:Boolean;Ini_Periodo:TDateTime):TGeral;
var
Linhas,NumLinha, NumCol : Integer;
data1 : TDateTime;
Ano,Mes,Dia : word;
i,tamSet,indSet,indNum, indCod : Integer;
contServ : integer;
tcampo, tsetatual : string;
begin
if Ini_Periodo = 0 then
begin
  DecodeDate(Data2,Ano,Mes,Dia);
  Dia   := 1;
  Data1 := EncodeDate(Ano,Mes,Dia);
end
else
begin
  DecodeDate(Data2,Ano,Mes,Dia);
  Dia   := 1;
  Data2 := EncodeDate(Ano,Mes,Dia);
  Data2 := Data2 - 1;
  DecodeDate(Ini_periodo,Ano,Mes,Dia);
  Dia   := 1;
  Data1 := EncodeDate(Ano,Mes,Dia);
end;

Result.vetSetores := nil;
tamSet := 15;
SetLength(Result.VetSetores,tamSet);
if DmTrab.tblPrecoPrg.Active = false then
   DmTrab.tblPrecoPrg.Active := true;

with DmTrab.tblLancPrg do
begin
  if active = false then  active := true;
  IndexDefs.Update;

  IndexName := 'ILANC1';
  SetKey;
  FieldbyName('DATA').AsDateTime := Data1;
  FieldbyName('GLEBA').AsString := '';
  FieldbyName('NUM_MOD').AsString := '';
  FieldbyName('TIPO').AsString := '';
  FieldbyName('PROD').AsString := '';
  FieldbyName('ARQ').AsString := '';
  FieldbyName('CODSER').AsString := '';
  FieldbyName('CHAVE').AsString := '';
  GoToNearest;
  while not(Eof = true)  and
     (FieldbyName('DATA').AsDateTime >= data1) and
      (FieldbyName('DATA').AsDateTime <= data2)
  do
  begin
  indset := -1;
  tsetatual := FieldByName('SETOR').AsString;
  if tsetatual = '' then
     tsetatual :=  SetorAtual(FieldByName('GLEBA').AsString);

  for i := 0 to high(Result.VetSetores) do
    if (Result.VetSetores[i].setor = tsetatual) or  //FieldByName('SETOR').AsString) or
       (Result.VetSetores[i].setor = '') then
    begin
      if (Result.VetSetores[i].setor = '') then
      begin
          Result.VetSetores[i].setor := tsetatual; //FieldByName('SETOR').AsString;
          if high(Result.VetSetores[i].Modelos) = -1 then
          begin
            Result.VetSetores[i].tamMod := 4;
            SetLength(Result.VetSetores[i].Modelos,Result.VetSetores[i].tamMod);
          end;
      end;
      indset := i;
      break;
    end;

    if indset = -1 then
    begin
     indSet := high(Result.VetSetores)+1;
     INC(TamSet,4);
     SetLength(Result.VetSetores,tamSet);
     Result.VetSetores[indSet].setor := tsetatual; //FieldByName('SETOR').AsString;
    end;



  indNum := -1;
  for i := 0 to high(Result.VetSetores[indSet].Modelos) do
    if (Result.VetSetores[indSet].Modelos[i].Modelo = FieldByName('NUM_MOD').AsString) or
       (Result.VetSetores[indSet].Modelos[i].Modelo = '') then
    begin
      if (Result.VetSetores[indSet].Modelos[i].Modelo = '') then
      begin
          Result.VetSetores[indSet].Modelos[i].Modelo := FieldByName('NUM_MOD').AsString;
          if high(Result.VetSetores[indSet].Modelos[i].Acoes) = -1 then
          begin
            Result.VetSetores[indSet].Modelos[i].tamAcoes := 4;
            SetLength(Result.VetSetores[indSet].Modelos[i].Acoes,Result.VetSetores[indSet].Modelos[i].tamAcoes);
          end;
      end;
      indNum := i;
      break;
    end;
  if indNum = -1 then
  begin
     indNum := high(Result.VetSetores[indSet].Modelos)+1;
     INC(Result.VetSetores[indSet].TamMod,4);
     SetLength(Result.VetSetores[indSet].Modelos,Result.VetSetores[indSet].TamMod);
     Result.VetSetores[indSet].Modelos[indNum].Modelo := FieldByName('NUM_MOD').AsString;
  end;


  indCod := -1;
  for i := 0 to high(Result.VetSetores[indSet].Modelos[indNum].Acoes) do
    if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer = FieldByName('CHAVE').AsString) or
       (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
    begin
      if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
          Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  := FieldByName('CHAVE').AsString;
      indCod := i;
      break;
    end;
  if indCod = -1 then
  begin
     indCod := high(Result.VetSetores[indSet].Modelos[indNum].Acoes)+1;
     INC(Result.VetSetores[indSet].Modelos[indNum].TamAcoes,4);
     SetLength(Result.VetSetores[indSet].Modelos[indNum].Acoes,
           Result.VetSetores[indSet].Modelos[indNum].TamAcoes);
     Result.VetSetores[indSet].Modelos[indNum].Acoes[indcod].CodSer  := FieldByName('CHAVE').AsString;
  end;

  Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Quant :=
          Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Quant +
              FieldByName('QUANT').AsFloat;
    Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor :=
          Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor +
             FieldByName('QUANT').AsFloat *
      PrecoItemsPrg(FieldByName('Num_mod').asString,
             FieldByName('Arq').asString,
             FieldByName('Chave').asString,
             FieldByName('CodSer').asString,
             FieldByName('Data').asDateTime,FieldByName('SETOR').AsString,
             FieldByName('GLEBA').AsString) ;
            // FieldByName('CodSer').asString,
             // FieldByName('Tipo').asString,
             //FieldByName('Prod').asString,
  Next;
  end;
  if active = true then  active := false;
end;

if DmTrab.tblPrecoPrg.Active = true then DmTrab.tblPrecoPrg.Active := false;


end;








function RazaoQueryContabil(data2:TDateTime;Lista:Tstrings):TList;
var
data1 : TDateTime;
Ano,Mes,Dia : word;
tfin,tcontfin, tdeb,tcre,tcont,thist,ttit : string;
tipofinanc : boolean;
Registro : TRegRazao;

begin
result := TList.Create;

DecodeDate(Data2,Ano,Mes,Dia);
Dia   := 1;
Data1 := EncodeDate(Ano,Mes,Dia);

tfin := PegLista(Lista,'TIPO');
tdeb := PegLista(Lista,'DEB');
tcre := PegLista(Lista,'CRE');
tCont := PegLista(Lista,'CONTA');
tContFin := PegLista(Lista,'CTAFIN');
tHist   := PegLista(Lista,'HIST');
ttit := PegLista(Lista,'TIT');

tipofinanc := false;
if tfin = 'Ambos' then tfin := '';
if tfin <> '' then
   if tfin = 'Finan' then tipofinanc := true;

with DmTrab.tblMovfin do
begin
   if active = false then  active := true;
   IndexDefs.Update;

   IndexName := 'IMOV1';
   SetKey;
   FieldbyName('DATA').AsDateTime := Data1;
   GoToNearest;
   while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= data1) and
       (FieldbyName('DATA').AsDateTime <= data2)
   do
   begin
     if (tfin <> '') and (FieldByName('TP_FIN').AsBoolean <> tipofinanc) then
     begin
        Next;
        Continue;
     end;
     if (ttit <> '') and (not CondicaoValida(ttit,FieldByName('FORN').AsString)) then
     begin
        Next;
        Continue;
     end;
     if (thist <> '') and (not CondicaoValida(thist,FieldByName('HIST').AsString)) then
     begin
        Next;
        Continue;
     end;

     if (tdeb <> '') and (not CondicaoValida(tdeb,FieldByName('DEBITO').AsString)) then
     begin
        Next;
        Continue;
     end;

     if (tcre <> '') and (not CondicaoValida(tcre,FieldByName('CREDITO').AsString)) then
     begin
        Next;
        Continue;
     end;
     if (tCont <> '') and (not CondicaoValida(tcont,FieldByName('CREDITO').AsString))
        and (not CondicaoValida(tcont,FieldByName('DEBITO').AsString)) then
     begin
        Next;
        Continue;
     end;
     if (tContFin <> '') and (not CondicaoFinValida(tcontFin,FieldByName('CREDITO').AsString))
        and (not CondicaoFinValida(tcontFin,FieldByName('DEBITO').AsString)) then
     begin
        Next;
        Continue;
     end;
     registro         := TRegRazao.Create;
     registro.data    := FieldByName('DATA').AsDateTime;
     if FieldByName('DOC_FISC').AsString <> '' then
     begin
         if  trim(FieldByName('DOC_FISC').AsString) <> '' then
             registro.doc     := 'NF'+trim(FieldByName('DOC_FISC').AsString);
         registro.titular := trim(PegFornecedor(FieldByName('EMISSOR').AsString));
     end
     else
     begin
         registro.titular := FieldByName('FORN').AsString;
         if trim(FieldByName('DOC').AsString) <> '' then
            registro.doc     := 'CH'+trim(FieldByName('DOC').AsString);
     end;


     registro.valor   := FieldByName('VALOR').AsFloat;
     result.Add(registro);

     Next;
   end;
end;
end;







function RazaoQueryCtaCentro(data2:TDateTime;tsetor,tcentro,tnum,tcodser,ttipo:string):TList;
var
data1 : TDateTime;
Ano,Mes,Dia : word;
Registro : TRegRazao;
tdoc : string;
ticodser : integer;
//VetSetores : array of TSetor;
begin
result := TList.Create;
DecodeDate(Data2,Ano,Mes,Dia);
Dia   := 1;
Data1 := EncodeDate(Ano,Mes,Dia);

if ttipo <> '' then
   ticodser := strtoint(ttipo)
else
   ticodser := 0;

with DmTrab.tblCtaCentro do
begin
   if active = false then  active := true;
   IndexDefs.Update;

   IndexName := 'ICTAC2';
   SetKey;
   FieldbyName('DATA').AsDateTime := Data1;
   GoToNearest;
   while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= data1) and
       (FieldbyName('DATA').AsDateTime <= data2)
   do
   begin
   if (tcentro <> '')  and (tcentro <> FieldByName('CENTRO').AsString) then
   begin
      next;
      continue;
   end;
   if FieldByName('ICODSER').AsInteger = ticodser then
   begin
     if (tsetor <> '')  and (tsetor <> FieldByName('SETOR').AsString) then
        next
     else
     begin
        if (tnum <> '')  and (tnum <> FieldByName('NUM_MOD').AsString) then
            next
        else
        begin
           if (tcodser <> '')  and (tcodser <> FieldByName('CODSER').AsString) then
              next
           else
           begin
              registro         := TRegRazao.Create;
              registro.data    := FieldByName('DATA').AsDateTime;
            //  registro.titular := FieldByName('FORN').AsString;
            //  registro.doc     := FieldByName('DOC').AsString;
              registro.valor   := FieldByName('VALOR').AsFloat;
              tdoc := FieldByName('DOC').AsString;
              with DmTrab.tblMovfin do
              begin
                if active = false then  active := true;
                IndexDefs.Update;
                IndexName := 'IMOV1';
                SetKey;
                FieldbyName('DOC_DUPL').AsString := tdoc;
                GoToNearest;
                while not(Eof = true)  and
                 (FieldbyName('DOC_DUPL').Asstring = tdoc) do
                begin
                   if FieldByName('FORN').AsString <> '' then
                   begin
                      registro.titular := FieldByName('FORN').AsString;
                      registro.doc     := FieldByName('DOCFISC').AsString;
                   end;
                   Next;

                end;
                if active = true then  active := false;
              end;

              result.Add(registro);
             Next;
           end;
        end;

     end;

   end
   else
     Next;
   end;
 end;
end;


{function RazaoQueryTrabalho(Data2:TDateTime;tsetor,tnum,tcodser,nomecampo:string):TList;
var

data1 : TDateTime;
Ano,Mes,Dia : word;
//VetSetores : array of TSetor;
i,tamSet,indSet,indNum, indCod : Integer;
contServ : integer;
tcampo, tdoc : string;
total : double;
Registro : TRegRazao;
begin
result := TList.Create;

DecodeDate(Data2,Ano,Mes,Dia);
Dia   := 1;
Data1 := EncodeDate(Ano,Mes,Dia);


total := 0;
with DmTrab.tblParcMov do
begin
  if active = false then  active := true;
  IndexDefs.Update;

  IndexName := 'IMPAR2';
  SetKey;
  FieldbyName('DATA').AsDateTime := Data1;
  FieldbyName('GLEBA').AsString := '';
  FieldbyName('NUM_MOD').AsString := '';
  FieldbyName('TIPO').AsString := '';
  FieldbyName('PROD').AsString := '';
  FieldbyName('CODSER').AsString := '';
  GoToNearest;
  while not(Eof = true)  and
     (FieldbyName('DATA').AsDateTime >= data1) and
      (FieldbyName('DATA').AsDateTime <= data2)
  do
  begin
    if (tsetor <> '')  and (tsetor <> FieldByName('SETOR').AsString) then
    begin
      next;
      continue;
    end;
    if (tnum <> '')  and (tnum <> FieldByName('NUM_MOD').AsString) then
    begin
      next;
      continue;
    end;
    if (tcodser <> '')  and (tcodser <> FieldByName('CODSER').AsString) then
    begin
       next;
       continue;
    end;
    if nomecampo <> 'QUANT' then
       total := Total +   FieldByName('BBVALOR').AsFloat
    else
       total := Total +   FieldByName('QUANT').AsFloat;
    next;
  end;
  if active = true then  active := false;
end;

if Total <> 0 then
begin
   registro         := TRegRazao.Create;
   registro.data    := Data2;
   registro.titular := 'COOPERVALE ';
   registro.doc     := 'Planilha ';
   registro.valor   := total;
   total := 0;
   result.Add(registro);
end;


with DmTrab.tblCoopMov do
begin
  if active = false then  active := true;
  IndexDefs.Update;
  IndexName := 'IMCOO1';
  SetKey;
  FieldbyName('DATA').AsDateTime := Data1;
  FieldbyName('GLEBA').AsString := '';
  GoToNearest;
  while not(Eof = true)  and
     (FieldbyName('DATA').AsDateTime >= data1) and
      (FieldbyName('DATA').AsDateTime <= data2)
  do
  begin
    if (tsetor <> '')  and (tsetor <> FieldByName('SETOR').AsString) then
    begin
      next;
      continue;
    end;
    if (tnum <> '')  and (tnum <> FieldByName('NUM_MOD').AsString) then
    begin
      next;
      continue;
    end;
    if (tcodser <> '')  and (tcodser <> FieldByName('CODSER').AsString) then
    begin
       next;
       continue;
    end;
    if nomecampo <> 'QUANT' then
       total := Total +   FieldByName('BVALOR').AsFloat
    else
       total := Total +   FieldByName('QUANT').AsFloat;
    next;
  end;
  if active = true then  active := false;
end;

if Total <> 0 then
begin
   registro         := TRegRazao.Create;
   registro.data    := Data2;
   registro.titular := 'COOTRASB ';
   registro.doc     := 'Planilha ';
   registro.valor   := total;
   total := 0;
   result.Add(registro);
end;


with DmTrab.tblCltFolha do
begin
  if active = false then  active := true;
  IndexDefs.Update;
  IndexName := 'ICLOF1';
  SetKey;
  FieldbyName('DATA').AsDateTime := Data1;
  FieldbyName('CENTRO').AsString := '';
  GoToNearest;
  while not(Eof = true)  and
     (FieldbyName('DATA').AsDateTime >= data1) and
      (FieldbyName('DATA').AsDateTime <= data2)
  do
  begin
    if (tsetor <> '')  and (tsetor <> FieldByName('SETOR').AsString) then
    begin
      next;
      continue;
    end;
    if (tnum <> '')  and (tnum <> FieldByName('NUM_MOD').AsString) then
    begin
      next;
      continue;
    end;
    if (tcodser <> '')  and (tcodser <> FieldByName('CODSER').AsString) then
    begin
       next;
       continue;
    end;
    if nomecampo = 'QUANT' then
        total:= Total  + FieldByName('QUANT').AsFloat
    else
      total := Total + ( FieldByName('SALARIO').AsFloat + FieldByName('VLR_HXA').AsFloat +
       FieldByName('VLR_HXN').AsFloat + FieldByName('FERIAS').AsFloat + FieldByName('VLR_HXS').AsFloat +
       FieldByName('FGTS_FE').AsFloat + FieldByName('FGTS').AsFloat +
       FieldByName('DECIMO').AsFloat + FieldByName('FGTS_DEC').AsFloat +
       FieldByName('EDUC').AsFloat + FieldByName('TERC').AsFloat);
    next;
  end;
  if active = true then  active := false;
end;
if Total <> 0 then
begin
   registro         := TRegRazao.Create;
   registro.data    := Data2;
   registro.titular := 'COOTRASB ';
   registro.doc     := 'Planilha ';
   registro.valor   := total ;
   total := 0;
   result.Add(registro);
end;

if nomecampo = 'QUANT' then exit;

// lancamentos pela contabilidade de Mao obra

with DmTrab.tblCtaCentro do
begin
   if active = false then  active := true;
   IndexDefs.Update;

   IndexName := 'ICTAC2';
   SetKey;
   FieldbyName('DATA').AsDateTime := Data1;
   GoToNearest;
   while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= data1) and
       (FieldbyName('DATA').AsDateTime <= data2)
   do
   begin
   if FieldByName('TIPOMOV').AsString <> '1' then // maodeobra
   begin
      Next;
      Continue;
   end;
   if (tsetor <> '')  and (tsetor <> FieldByName('SETOR').AsString) then
    begin
      next;
      continue;
    end;
    if (tnum <> '')  and (tnum <> FieldByName('NUM_MOD').AsString) then
    begin
      next;
      continue;
    end;
    if (tcodser <> '')  and (tcodser <> FieldByName('CODSER').AsString) then
    begin
       next;
       continue;
    end;
    registro         := TRegRazao.Create;
    registro.data    := FieldByName('DATA').AsDateTime;
            //  registro.titular := FieldByName('FORN').AsString;
            //  registro.doc     := FieldByName('DOC').AsString;
    registro.valor   := FieldByName('VALOR').AsFloat;
    tdoc := FieldByName('DOC').AsString;
    with DmTrab.tblMovfin do
    begin
       if active = false then  active := true;
       IndexDefs.Update;
       IndexName := 'IMOV1';
       SetKey;
       FieldbyName('DOC_DUPL').AsString := tdoc;
       GoToNearest;
       while not(Eof = true)  and
       (FieldbyName('DOC_DUPL').Asstring = tdoc) do
       begin
         if FieldByName('FORN').AsString <> '' then
         begin
            registro.titular := FieldByName('FORN').AsString;
            registro.doc     := FieldByName('DOC').AsString;
         end;
         Next;
       end;
       if active = true then  active := false;
    end;

    Next;
   end;
   if active = true then  active := false;
end;




end;//


function PegFornecedor(temissor:string):string;
begin
result := '';
if temissor = '' then exit;
with dmtrab.tblPlacon do
begin
   if active = false then active := TRUE;
   IndexDefs.Update;
   IndexName := 'IPLA1';
   SetKey;
   FieldbyName('NUMCONTA').AsString := temissor;
   if GoToKey = true then
      result := FieldbyName('DESCRICAO').AsString
end;

end;

procedure MonteQuery( var QRPesq:TQuery; tdado,tnomecampo:string);
var
 vetSub : TStrings;
 ind : integer;
begin
 vetSub := PegSubCampos(tdado);
 with QRPesq do
 for ind := 0 to (vetSub.Count - 1) do
 begin
    if ind = 0 then
       Sql.Add('and ( ')
    else
       Sql.Add('or ');
    Params.CreateParam(ftString,'P'+tnomecampo+inttoStr(ind),ptunKnown);
    Sql.Add('('+tnomecampo+' LIKE :P'+tnomecampo+inttoStr(ind)+')');
    ParambyName('P'+tnomecampo+inttoStr(ind)).AsString := '%'+vetSub.Strings[ind]+'%' ;
    if ind = (vetSub.Count - 1) then  Sql.Strings[sql.Count - 1] := Sql.Strings[sql.Count - 1] + ')';
  end;
 // vetSub.Free;
end;


function PegSubCampos(tcampo:string):TStrings;
var
ind : integer;
tsubvalor : string;
begin
   result := TStringList.Create;
   tsubvalor := tcampo;
   ind := pos('/',tsubvalor);
   while (ind <> 0) do
   begin
      Result.add(copy(tsubvalor,1,(ind-1)) );
      delete(tsubvalor,1,ind);
      ind := pos('/',tsubvalor);
   end;
   if tsubvalor <> '' then
      Result.add(tsubvalor);

end;


function ListaPrevPreco(tsetor,tgleba:string;Data1,Data2:TDateTime;tarq:integer):TList;
var
Ano,Mes,Dia : word;

//VetSetores : array of TSetor;
begin
Result := TList.Create;
Result.Clear;
with DmTrab.tblPrecoPrg do
begin
 //  active := false;
   if active = false then  active := true;
   First;
   while not(Eof = true)do
   begin
     if FieldbyName('DATA').isnull then
     begin
        Next;
        Continue;
     end;
     if FieldbyName('ARQ').ASInteger <> tarq then
     begin
        Next;
        Continue;
     end;
     //if tsetor <> '' then
     if tsetor <> FieldbyName('SETOR').asString then
     begin
           Next;
           Continue;
     end;

     if tgleba <> FieldbyName('GLEBA').asString then
     begin
       Next;
       Continue;
     end;
     if (FieldbyName('DATA').AsDateTime >= data1) and
         (FieldbyName('DATA').AsDateTime <= data2) then
         Result.Add(pointer(Recno));
     Next;
   end;
end;
end;


function EListaPrevPrg(tnum,tchave,tcodser,Tipo,DBCR,Setor,Gleba:string;Data1,Data2:TDateTime;tarq:integer;campoPrincipal:string):TList;
var
Ano,Mes,Dia : word;

//VetSetores : array of TSetor;
begin
Result := TList.Create;
Result.Clear;
with DmTrab.tblLancPrg do
begin
 //  active := false;
   if active = false then  active := true;
   First;
   while not(Eof = true)do
   begin
     if FieldbyName('DATA').isnull then
     begin
        Next;
        Continue;
     end;
     if trim(campoprincipal) <> '' then
     begin
        if FieldbyName(campoprincipal).isnull then
        begin
           Next;
           Continue;
        end;
     end;
     if FieldbyName('ARQ').ASInteger <> tarq then
     begin
        Next;
        Continue;
     end;
     if not ((FieldbyName('DATA').AsDateTime >= data1) and
         (FieldbyName('DATA').AsDateTime <= data2)) then
     begin
        Next;
        Continue;
     end;
     if trim(Setor) <> '' then
     begin
       if trim(FieldbyName('SETOR').AsString) <> trim(Setor) then
       begin
          Next;
          Continue;
       end;
     end;
     if trim(Gleba) <> '' then
     begin
       if trim(FieldbyName('GLEBA').AsString) <> trim(Gleba) then
       begin
          Next;
          Continue;
       end;
     end;


     if trim(tnum) <> '' then
     begin
       if trim(FieldbyName('NUM_MOD').AsString) <> trim(tnum) then
       begin
          Next;
          Continue;
       end;
     end;

     if trim(tchave) <> '' then
     begin
      if trim(FieldbyName('CHAVE').AsString) <> trim(tchave) then
      begin
         Next;
        Continue;
      end;
     end;

     if trim(tcodser) <> '' then
     begin
       if trim(FieldbyName('CODSER').AsString) <> TRIM(tcodser) then
       begin
         Next;
         Continue;
       end;
     end;
     if trim(dbcr) <> '' then
     begin
       if (trim(dbcr) = 'C') and (trim(FieldbyName('DBCR').AsString) <> trim(dbcr)) then
       begin
          Next;
          Continue;
       end;
       if (trim(dbcr) = 'D') and (trim(FieldbyName('DBCR').AsString) = 'C') then
       begin
          Next;
          Continue;
       end;
     end;

     if trim(tipo) <> '' then
     begin
       if trim(FieldbyName('ICODSER').AsString) <> trim(tipo) then
       begin
          Next;
          Continue;
       end;
     end;

     Result.Add(pointer(Recno));
     Next;
   end;
end;
end;

function EListaPrevPreco(tnum,tchave,tcodser,tipo,dbcr,setor,Gleba:string;Data1,Data2:TDateTime;tarq:integer):TList;
var
Ano,Mes,Dia : word;

//VetSetores : array of TSetor;
begin
Result := TList.Create;
Result.Clear;
with DmTrab.tblPrecoPrg do
begin
 //  active := false;
   if active = false then  active := true;
   First;
   while not(Eof = true)do
   begin
     if FieldbyName('DATA').isnull then
     begin
        Next;
        Continue;
     end;
     if FieldbyName('ARQ').ASInteger <> tarq then
     begin
        Next;
        Continue;
     end;
     //if tsetor <> '' then
     if FieldbyName('NUM_MOD').AsString <> tnum then
     begin
        Next;
        Continue;
     end;
     if FieldbyName('CHAVE').AsString <> tchave then
     begin
        Next;
        Continue;
     end;
     if FieldbyName('CODSER').AsString <> tcodser then
     begin
        Next;
        Continue;
     end;
     if (FieldbyName('DATA').AsDateTime >= data1) and
         (FieldbyName('DATA').AsDateTime <= data2) then
         Result.Add(pointer(Recno));
     Next;
   end;
end;
end;

function ListaPrevPrg(tsetor,tgleba:string;Data1,Data2:TDateTime;tarq:integer):TList;
var
Ano,Mes,Dia : word;

//VetSetores : array of TSetor;
begin
Result := TList.Create;
Result.Clear;
with DmTrab.tblLancPrg do
begin
 //  active := false;
   if active = false then  active := true;
   First;
   while not(Eof = true)do
   begin
     if FieldbyName('DATA').isnull then
     begin
        Next;
        Continue;
     end;
     if FieldbyName('ARQ').ASInteger <> tarq then
     begin
        Next;
        Continue;
     end;
     if FieldbyName('SETOR').AsString <> tsetor then
     begin
        Next;
        Continue;
     end;
     if FieldbyName('GLEBA').AsString <> tgleba then
     begin
        Next;
        Continue;
     end;

     if (FieldbyName('DATA').AsDateTime >= data1) and
         (FieldbyName('DATA').AsDateTime <= data2) then
         Result.Add(pointer(Recno));
     Next;
   end;
end;
end;


procedure MonteEspecialQuery( var QRPesq:TQuery; tdado,tcampo1,tcampo2:string);
var
 vetSub : TStrings;
 ind : integer;
// tlit : string;
begin
 vetSub := PegSubCampos(tdado);

 with QRPesq do
 begin
   if tcampo2 <> '' then
      Sql.Add('AND (  (')
   else
      Sql.Add('AND (  ');
   for ind := 0 to (vetSub.Count - 1) do
   begin
      if ind <> 0 then
         Sql.Add('or ');
      Params.CreateParam(ftString,'P'+tcampo1+inttoStr(ind),ptunKnown);
      Sql.Add('('+tcampo1+' = :P'+tcampo1+inttoStr(ind)+')');
      ParambyName('P'+tcampo1+inttoStr(ind)).AsString := vetSub.Strings[ind] ;
     // if ind = (vetSub.Count - 1) then  Sql.Strings[sql.Count - 1] := Sql.Strings[sql.Count - 1] + ')';
   end;
   if tcampo2 <> '' then
   begin
     Sql.Add(') OR ( ');
     for ind := 0 to (vetSub.Count - 1) do
     begin
       if (ind <> 0) then
         Sql.Add('or ');
       Params.CreateParam(ftString,'P'+tcampo2+inttoStr(ind),ptunKnown);
       Sql.Add('('+tcampo2+' = :P'+tcampo2+inttoStr(ind)+')');
       ParambyName('P'+tcampo2+inttoStr(ind)).AsString := vetSub.Strings[ind] ;
      // if ind = (vetSub.Count - 1) then  Sql.Strings[sql.Count - 1] := Sql.Strings[sql.Count - 1] + ')';
     end;
      Sql.Add(')');
   end;
   Sql.Add(')');
  end;
 // vetSub.Free;
end;


// devvolve setr/gleba/modelo
function Setor_Gleba_CargaTrabalho(Data2:TDateTime;IncluiServ:Boolean;Ini_Periodo:TDateTime):XGeral;
var
Linhas,NumLinha, NumCol : Integer;
data1 : TDateTime;
Ano,Mes,Dia : word;
i,tamSet,indSet,indNum, indCentro, IndCod : Integer;
contServ : integer;
tcampo, tsetatual, tcentroatual : string;
begin
if Ini_Periodo = 0 then
begin
  DecodeDate(Data2,Ano,Mes,Dia);
  Dia   := 1;
  Data1 := EncodeDate(Ano,Mes,Dia);
end
else
begin
  DecodeDate(Data2,Ano,Mes,Dia);
  Dia   := 1;
  Data2 := EncodeDate(Ano,Mes,Dia);
  Data2 := Data2 - 1;
  DecodeDate(Ini_periodo,Ano,Mes,Dia);
  Dia   := 1;
  Data1 := EncodeDate(Ano,Mes,Dia);
end;

Result.vetSetores := nil;
tamSet := 15;
SetLength(Result.VetSetores,tamSet);

with DmTrab.tblParcMov do
begin
  if active = false then  active := true;
  IndexDefs.Update;

  IndexName := 'IMPAR2';
  SetKey;
  FieldbyName('DATA').AsDateTime := Data1;
  FieldbyName('GLEBA').AsString := '';
  FieldbyName('NUM_MOD').AsString := '';
  FieldbyName('TIPO').AsString := '';
  FieldbyName('PROD').AsString := '';
  FieldbyName('CODSER').AsString := '';
  GoToNearest;
  while not(Eof = true)  and
     (FieldbyName('DATA').AsDateTime >= data1) and
      (FieldbyName('DATA').AsDateTime <= data2)
  do
  begin      //
  indset := -1;
  tsetatual := FieldByName('SETOR').AsString;
  if tsetatual = '' then
     tsetatual :=  SetorAtual(FieldByName('GLEBA').AsString);

  for i := 0 to high(Result.VetSetores) do
    if (Result.VetSetores[i].setor = tsetatual) or
       (Result.VetSetores[i].setor = '') then
    begin
      if (Result.VetSetores[i].setor = '') then
      begin
          Result.VetSetores[i].setor := tsetatual;

          if high(Result.VetSetores[i].Centros) = -1 then
          begin
            Result.VetSetores[i].tamCentro := 4;
            SetLength(Result.VetSetores[i].Centros,Result.VetSetores[i].tamCentro);
          end;
      end;
      indset := i;
      break;
    end;

    if indset = -1 then
    begin
     indSet := high(Result.VetSetores)+1;
     INC(TamSet,4);
     SetLength(Result.VetSetores,tamSet);
     Result.VetSetores[indSet].setor := tsetatual; //FieldByName('SETOR').AsString;
    end;



  indCentro := -1;
  for i := 0 to high(Result.VetSetores[indSet].Centros) do
    if (Result.VetSetores[indSet].Centros[i].Centro = FieldByName('GLEBA').AsString) or
       (Result.VetSetores[indSet].Centros[i].Centro = '') then
    begin
      if (Result.VetSetores[indSet].Centros[i].Centro = '') then
      begin
          Result.VetSetores[indSet].Centros[i].Centro := FieldByName('GLEBA').AsString;
          if high(Result.VetSetores[indSet].Centros[i].Modelos) = -1 then
          begin
            Result.VetSetores[indSet].Centros[i].tamMod := 4;
            SetLength(Result.VetSetores[indSet].Centros[i].Modelos,Result.VetSetores[indSet].Centros[i].tamMod);
          end;
      end;
      indCentro := i;
      break;
    end;
  if indCentro = -1 then
  begin
     indCentro := high(Result.VetSetores[indSet].Centros)+1;
     INC(Result.VetSetores[indSet].TamCentro,4);
     SetLength(Result.VetSetores[indSet].Centros,Result.VetSetores[indSet].TamCentro);
     Result.VetSetores[indSet].Centros[indCentro].Centro := FieldByName('GLEBA').AsString;
  end;




  indNum := -1;
  for i := 0 to high(Result.VetSetores[indSet].Centros[indCentro].Modelos) do
    if (Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo = FieldByName('NUM_MOD').AsString) or
       (Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo = '') then
    begin
      if (Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo = '') then
      begin
          Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo := FieldByName('NUM_MOD').AsString;
          if high(Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Acoes) = -1 then
          begin
            Result.VetSetores[indSet].Centros[indCentro].Modelos[i].tamAcoes := 4;
            SetLength(Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Acoes,Result.VetSetores[indSet].Centros[indCentro].Modelos[i].tamAcoes);
          end;
      end;
      indNum := i;
      break;
    end;
  if indNum = -1 then
  begin
     indNum := high(Result.VetSetores[indSet].Centros[indCentro].Modelos)+1;
     INC(Result.VetSetores[indSet].Centros[indCentro].TamMod,4);
     SetLength(Result.VetSetores[indSet].Centros[indCentro].Modelos,Result.VetSetores[indSet].Centros[indCentro].TamMod);
     Result.VetSetores[indSet].Centros[indCentro].Modelos[indNum].Modelo := FieldByName('NUM_MOD').AsString;
  end;


  indCod := -1;
  for i := 0 to high(Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes) do
    if (Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[i].CodSer = FieldByName('CODSER').AsString) or
       (Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[i].CodSer  = '') then
    begin
      if (Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[i].CodSer  = '') then
          Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[i].CodSer  := FieldByName('CODSER').AsString;
      indCod := i;
      break;
    end;
  if indCod = -1 then
  begin
     indCod := high(Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes)+1;
     INC(Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].TamAcoes,4);
     SetLength(Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes,
           Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].TamAcoes);
     Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[indcod].CodSer  := FieldByName('CODSER').AsString;
  end;

  Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[IndCod].Quant :=
          Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[IndCod].Quant +
              FieldByName('QUANT').AsFloat;
    Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[IndCod].Valor :=
          Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[IndCod].Valor +
              FieldByName('BBVALOR').AsFloat;
  Next;
  end;
  if active = true then  active := false;
end;



with DmTrab.tblCoopMov do
begin
  if active = false then  active := true;
  IndexDefs.Update;
  IndexName := 'IMCOO1';
  SetKey;
  FieldbyName('DATA').AsDateTime := Data1;
  FieldbyName('GLEBA').AsString := '';
  GoToNearest;
  while not(Eof = true)  and
     (FieldbyName('DATA').AsDateTime >= data1) and
      (FieldbyName('DATA').AsDateTime <= data2)
  do
  begin //
  indset := -1;
  tsetatual := FieldByName('SETOR').AsString;
  if tsetatual = '' then
     tsetatual :=  SetorAtual(FieldByName('GLEBA').AsString);

  for i := 0 to high(Result.VetSetores) do
    if (Result.VetSetores[i].setor = tsetatual) or
       (Result.VetSetores[i].setor = '') then
    begin
      if (Result.VetSetores[i].setor = '') then
      begin
          Result.VetSetores[i].setor := tsetatual;

          if high(Result.VetSetores[i].Centros) = -1 then
          begin
            Result.VetSetores[i].tamCentro := 4;
            SetLength(Result.VetSetores[i].Centros,Result.VetSetores[i].tamCentro);
          end;
      end;
      indset := i;
      break;
    end;

    if indset = -1 then
    begin
     indSet := high(Result.VetSetores)+1;
     INC(TamSet,4);
     SetLength(Result.VetSetores,tamSet);
     Result.VetSetores[indSet].setor := tsetatual; //FieldByName('SETOR').AsString;
    end;



  indCentro := -1;
  for i := 0 to high(Result.VetSetores[indSet].Centros) do
    if (Result.VetSetores[indSet].Centros[i].Centro = FieldByName('GLEBA').AsString) or
       (Result.VetSetores[indSet].Centros[i].Centro = '') then
    begin
      if (Result.VetSetores[indSet].Centros[i].Centro = '') then
      begin
          Result.VetSetores[indSet].Centros[i].Centro := FieldByName('GLEBA').AsString;
          if high(Result.VetSetores[indSet].Centros[i].Modelos) = -1 then
          begin
            Result.VetSetores[indSet].Centros[i].tamMod := 4;
            SetLength(Result.VetSetores[indSet].Centros[i].Modelos,Result.VetSetores[indSet].Centros[i].tamMod);
          end;
      end;
      indCentro := i;
      break;
    end;
  if indCentro = -1 then
  begin
     indCentro := high(Result.VetSetores[indSet].Centros)+1;
     INC(Result.VetSetores[indSet].TamCentro,4);
     SetLength(Result.VetSetores[indSet].Centros,Result.VetSetores[indSet].TamCentro);
     Result.VetSetores[indSet].Centros[indCentro].Centro := FieldByName('GLEBA').AsString;
  end;




  indNum := -1;
  for i := 0 to high(Result.VetSetores[indSet].Centros[indCentro].Modelos) do
    if (Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo = FieldByName('NUM_MOD').AsString) or
       (Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo = '') then
    begin
      if (Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo = '') then
      begin
          Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo := FieldByName('NUM_MOD').AsString;
          if high(Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Acoes) = -1 then
          begin
            Result.VetSetores[indSet].Centros[indCentro].Modelos[i].tamAcoes := 4;
            SetLength(Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Acoes,Result.VetSetores[indSet].Centros[indCentro].Modelos[i].tamAcoes);
          end;
      end;
      indNum := i;
      break;
    end;
  if indNum = -1 then
  begin
     indNum := high(Result.VetSetores[indSet].Centros[indCentro].Modelos)+1;
     INC(Result.VetSetores[indSet].Centros[indCentro].TamMod,4);
     SetLength(Result.VetSetores[indSet].Centros[indCentro].Modelos,Result.VetSetores[indSet].Centros[indCentro].TamMod);
     Result.VetSetores[indSet].Centros[indCentro].Modelos[indNum].Modelo := FieldByName('NUM_MOD').AsString;
  end;


  indCod := -1;
  for i := 0 to high(Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes) do
    if (Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[i].CodSer = FieldByName('CODSER').AsString) or
       (Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[i].CodSer  = '') then
    begin
      if (Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[i].CodSer  = '') then
          Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[i].CodSer  := FieldByName('CODSER').AsString;
      indCod := i;
      break;
    end;
  if indCod = -1 then
  begin
     indCod := high(Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes)+1;
     INC(Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].TamAcoes,4);
     SetLength(Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes,
           Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].TamAcoes);
     Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[indcod].CodSer  := FieldByName('CODSER').AsString;
  end;

  Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[IndCod].Quant :=
          Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[IndCod].Quant +
              FieldByName('QUANT').AsFloat;
    Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[IndCod].Valor :=
          Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[IndCod].Valor +
              FieldByName('BVALOR').AsFloat;
  Next;
  {tsetatual := FieldByName('SETOR').AsString;
  if tsetatual = '' then
     tsetatual :=  SetorAtual(FieldByName('GLEBA').AsString);

  indset := -1;
  for i := 0 to high(Result.VetSetores) do
    if (Result.VetSetores[i].setor = tsetatual) or //FieldByName('SETOR').AsString) or
       (Result.VetSetores[i].setor = '') then
    begin
      if (Result.VetSetores[i].setor = '') then
      begin
          Result.VetSetores[i].setor := tsetatual; //FieldByName('SETOR').AsString;
          if high(Result.VetSetores[i].Centros[indCentro].Modelos) = -1 then
          begin
            Result.VetSetores[i].Centros[indCentro].tamMod := 4;
            SetLength(Result.VetSetores[i].Centros[indCentro].Modelos,Result.VetSetores[i].Centros[indCentro].tamMod);
          end;
      end;
      indset := i;
      break;
    end;
  if indset = -1 then
  begin
     indSet := high(Result.VetSetores)+1;
     INC(TamSet,4);
     SetLength(Result.VetSetores,tamSet);
     Result.VetSetores[indSet].setor := FieldByName('SETOR').AsString;
  end;



  indNum := -1;
  for i := 0 to high(Result.VetSetores[indSet].Centros[indCentro].Modelos) do
    if (Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo = FieldByName('NUM_MOD').AsString) or
       (Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo = '') then
    begin
      if (Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo = '') then
      begin
          Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo := FieldByName('NUM_MOD').AsString;
          if high(Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Acoes) = -1 then
          begin
            Result.VetSetores[indSet].Centros[indCentro].Modelos[i].tamAcoes := 4;
            SetLength(Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Acoes,Result.VetSetores[indSet].Centros[indCentro].Modelos[i].tamAcoes);
          end;
      end;
      indNum := i;
      break;
    end;
  if indNum = -1 then
  begin
     indNum := high(Result.VetSetores[indSet].Centros[indCentro].Modelos)+1;
     INC(Result.VetSetores[indSet].Centros[indCentro].TamMod,4);
     SetLength(Result.VetSetores[indSet].Centros[indCentro].Modelos,Result.VetSetores[indSet].Centros[indCentro].TamMod);
     Result.VetSetores[indSet].Centros[indCentro].Modelos[indNum].Modelo := FieldByName('NUM_MOD').AsString;
  end;


  indCod := -1;
  for i := 0 to high(Result.VetSetores[indSet].Modelos[indNum].Acoes) do
    if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer = FieldByName('CODSER').AsString) or
       (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
    begin
      if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
          Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  := FieldByName('CODSER').AsString;
      indCod := i;
      break;
    end;
  if indCod = -1 then
  begin
     indCod := high(Result.VetSetores[indSet].Modelos[indNum].Acoes)+1;
     INC(Result.VetSetores[indSet].Modelos[indNum].TamAcoes,4);
     SetLength(Result.VetSetores[indSet].Modelos[indNum].Acoes,
           Result.VetSetores[indSet].Modelos[indNum].TamAcoes);
     Result.VetSetores[indSet].Modelos[indNum].Acoes[indcod].CodSer  := FieldByName('CODSER').AsString;
  end;

   Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Quant :=
          Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Quant +
              FieldByName('QUANT').AsFloat;
    Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor :=
          Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor +
              FieldByName('BVALOR').AsFloat;
  Next;
  end;
  if active = true then  active := false;
end;

with DmTrab.tblCltFolha do
begin
  if active = false then  active := true;
  IndexDefs.Update;
  IndexName := 'ICLOF1';
  SetKey;
  FieldbyName('DATA').AsDateTime := Data1;
  FieldbyName('CENTRO').AsString := '';
  GoToNearest;
  while not(Eof = true)  and
     (FieldbyName('DATA').AsDateTime >= data1) and
      (FieldbyName('DATA').AsDateTime <= data2)
  do
  begin
  indset := -1;
  tsetatual := FieldByName('SETOR').AsString;
  if tsetatual = '' then
     tsetatual :=  SetorAtual(FieldByName('CENTRO').AsString);

  for i := 0 to high(Result.VetSetores) do
    if (Result.VetSetores[i].setor = tsetatual) or
       (Result.VetSetores[i].setor = '') then
    begin
      if (Result.VetSetores[i].setor = '') then
      begin
          Result.VetSetores[i].setor := tsetatual;

          if high(Result.VetSetores[i].Centros) = -1 then
          begin
            Result.VetSetores[i].tamCentro := 4;
            SetLength(Result.VetSetores[i].Centros,Result.VetSetores[i].tamCentro);
          end;
      end;
      indset := i;
      break;
    end;

    if indset = -1 then
    begin
     indSet := high(Result.VetSetores)+1;
     INC(TamSet,4);
     SetLength(Result.VetSetores,tamSet);
     Result.VetSetores[indSet].setor := tsetatual; //FieldByName('SETOR').AsString;
    end;



  indCentro := -1;
  for i := 0 to high(Result.VetSetores[indSet].Centros) do
    if (Result.VetSetores[indSet].Centros[i].Centro = FieldByName('CENTRO').AsString) or
       (Result.VetSetores[indSet].Centros[i].Centro = '') then
    begin
      if (Result.VetSetores[indSet].Centros[i].Centro = '') then
      begin
          Result.VetSetores[indSet].Centros[i].Centro := FieldByName('CENTRO').AsString;
          if high(Result.VetSetores[indSet].Centros[i].Modelos) = -1 then
          begin
            Result.VetSetores[indSet].Centros[i].tamMod := 4;
            SetLength(Result.VetSetores[indSet].Centros[i].Modelos,Result.VetSetores[indSet].Centros[i].tamMod);
          end;
      end;
      indCentro := i;
      break;
    end;
  if indCentro = -1 then
  begin
     indCentro := high(Result.VetSetores[indSet].Centros)+1;
     INC(Result.VetSetores[indSet].TamCentro,4);
     SetLength(Result.VetSetores[indSet].Centros,Result.VetSetores[indSet].TamCentro);
     Result.VetSetores[indSet].Centros[indCentro].Centro := FieldByName('CENTRO').AsString;
  end;




  indNum := -1;
  for i := 0 to high(Result.VetSetores[indSet].Centros[indCentro].Modelos) do
    if (Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo = FieldByName('NUM_MOD').AsString) or
       (Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo = '') then
    begin
      if (Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo = '') then
      begin
          Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Modelo := FieldByName('NUM_MOD').AsString;
          if high(Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Acoes) = -1 then
          begin
            Result.VetSetores[indSet].Centros[indCentro].Modelos[i].tamAcoes := 4;
            SetLength(Result.VetSetores[indSet].Centros[indCentro].Modelos[i].Acoes,Result.VetSetores[indSet].Centros[indCentro].Modelos[i].tamAcoes);
          end;
      end;
      indNum := i;
      break;
    end;
  if indNum = -1 then
  begin
     indNum := high(Result.VetSetores[indSet].Centros[indCentro].Modelos)+1;
     INC(Result.VetSetores[indSet].Centros[indCentro].TamMod,4);
     SetLength(Result.VetSetores[indSet].Centros[indCentro].Modelos,Result.VetSetores[indSet].Centros[indCentro].TamMod);
     Result.VetSetores[indSet].Centros[indCentro].Modelos[indNum].Modelo := FieldByName('NUM_MOD').AsString;
  end;


  indCod := -1;
  for i := 0 to high(Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes) do
    if (Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[i].CodSer = FieldByName('CODSER').AsString) or
       (Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[i].CodSer  = '') then
    begin
      if (Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[i].CodSer  = '') then
          Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[i].CodSer  := FieldByName('CODSER').AsString;
      indCod := i;
      break;
    end;
  if indCod = -1 then
  begin
     indCod := high(Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes)+1;
     INC(Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].TamAcoes,4);
     SetLength(Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes,
           Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].TamAcoes);
     Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[indcod].CodSer  := FieldByName('CODSER').AsString;
  end;

  Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[IndCod].Quant :=
          Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[IndCod].Quant +
              FieldByName('QUANT').AsFloat;
    Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[IndCod].Valor :=
          Result.VetSetores[indSet].Centros[IndCentro].Modelos[indNum].Acoes[IndCod].Valor +
             ( FieldByName('SALARIO').AsFloat + FieldByName('GRATIF').AsFloat+ FieldByName('VLR_HXA').AsFloat + FieldByName('VLR_HXS').AsFloat +
         FieldByName('VLR_HXN').AsFloat + FieldByName('FERIAS').AsFloat +
         FieldByName('FGTS_FE').AsFloat + FieldByName('FGTS').AsFloat +
         FieldByName('DECIMO').AsFloat + FieldByName('FGTS_DEC').AsFloat +
         FieldByName('EDUC').AsFloat + FieldByName('TERC').AsFloat);
  Next;
  end;
  if active = true then  active := false;
end;






{if IncluiServ = false then exit;

with DmTrab.tblCtaCentro do
begin
   if active = false then  active := true;
   IndexDefs.Update;

   IndexName := 'ICTAC2';
   SetKey;
   FieldbyName('DATA').AsDateTime := Data1;
   GoToNearest;
   while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= data1) and
       (FieldbyName('DATA').AsDateTime <= data2)
   do
   begin
   if FieldByName('ICODSER').AsInteger = 1 then // maodeobra
   begin

     indset := -1;
     tsetatual := FieldByName('SETOR').AsString;
     /* as glebas não estão sendo preenchidas (11.01.01)*/

     for i := 0 to high(Result.VetSetores) do
       if (Result.VetSetores[i].setor = tsetatual) or //FieldByName('SETOR').AsString) or
          (Result.VetSetores[i].setor = '') then
       begin
          if (Result.VetSetores[i].setor = '') then
          begin
             Result.VetSetores[i].setor := tsetatual; //FieldByName('SETOR').AsString;
             if high(Result.VetSetores[i].Modelos) = -1 then
             begin
               Result.VetSetores[i].tamMod := 4;
               SetLength(Result.VetSetores[i].Modelos,Result.VetSetores[i].tamMod);
             end;
          end;
          indset := i;
          break;
       end;
       if indset = -1 then
       begin
         indSet := high(Result.VetSetores)+1;
         INC(TamSet,4);
         SetLength(Result.VetSetores,tamSet);
         Result.VetSetores[indSet].setor := FieldByName('SETOR').AsString;
       end;

       indNum := -1;
       for i := 0 to high(Result.VetSetores[indSet].Modelos) do
       if (Result.VetSetores[indSet].Modelos[i].Modelo = FieldByName('NUM_MOD').AsString) or
          (Result.VetSetores[indSet].Modelos[i].Modelo = '') then
       begin
          if (Result.VetSetores[indSet].Modelos[i].Modelo = '') then
          begin
             Result.VetSetores[indSet].Modelos[i].Modelo := FieldByName('NUM_MOD').AsString;
             if high(Result.VetSetores[indSet].Modelos[i].Acoes) = -1 then
             begin
               Result.VetSetores[indSet].Modelos[i].tamAcoes := 4;
               SetLength(Result.VetSetores[indSet].Modelos[i].Acoes,Result.VetSetores[indSet].Modelos[i].tamAcoes);
             end;
         end;
         indNum := i;
         break;
       end;
       if indNum = -1 then
       begin
         indNum := high(Result.VetSetores[indSet].Modelos)+1;
         INC(Result.VetSetores[indSet].TamMod,4);
          SetLength(Result.VetSetores[indSet].Modelos,Result.VetSetores[indSet].TamMod);
         Result.VetSetores[indSet].Modelos[indNum].Modelo := FieldByName('NUM_MOD').AsString;
       end;

       indCod := -1;
       for i := 0 to high(Result.VetSetores[indSet].Modelos[indNum].Acoes) do
          if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer = FieldByName('CODSER').AsString) or
             (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
          begin
          if (Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  = '') then
              Result.VetSetores[indSet].Modelos[indNum].Acoes[i].CodSer  := FieldByName('CODSER').AsString;
             indCod := i;
             break;
          end;
       if indCod = -1 then
       begin
          indCod := high(Result.VetSetores[indSet].Modelos[indNum].Acoes)+1;
          INC(Result.VetSetores[indSet].Modelos[indNum].TamAcoes,4);
          SetLength(Result.VetSetores[indSet].Modelos[indNum].Acoes,
            Result.VetSetores[indSet].Modelos[indNum].TamAcoes);
          Result.VetSetores[indSet].Modelos[indNum].Acoes[indcod].CodSer  := FieldByName('CODSER').AsString;
       end;

       Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor :=
          Result.VetSetores[indSet].Modelos[indNum].Acoes[IndCod].Valor +
              FieldByName('VALOR').AsFloat;
       Next;
   end
   else
     Next;

   end;
   if active = true then  active := false;
end;


end;
        }






end.
