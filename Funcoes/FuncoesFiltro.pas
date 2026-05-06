unit FuncoesFiltro;

interface
uses
  Windows,  Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,ComCtrls,
  Dialogs, DBCtrls,DB,   ExtCtrls,  Mask,  OleServer, Excel2000,funcoes_server,funcoes_conversao;
                       //DBTables,
  type
  TObjPai = class(TObject)
    pai : string;
    filhos : boolean;
    titulo : string;
    node : TTreeNode;
  end;


  function Codifique(Lista:TStrings):string;
  function CodigoInterno(Lista:TStrings):string;
  function Decodifique(tcampo:string):TStrings;
  function PegLista(Lista:TStrings;tcampo:string):string;
  function CarregaCampo(text1,text2:string):TStrings;
  function CarregaTabelas(text:string):TStrings;
  function QuebreCampos(text:string):TStrings;
  function CarregaTema:TStrings;
  function slstrtoInt(tcampo:string):integer;
  function CarregaPEmpresa(text:string):TStrings;
  function PegCampo(Lista:TStrings):string;
  function QuandoMudaTema(ItemIndex:Integer;Lista:Tstrings):TStrings;
  function QuandoMudaTabela(ItemIndex:Integer;Lista:Tstrings):TStrings;
  function QuandoMudaCampo(ItemIndex:Integer;Lista:Tstrings):TStrings;
  function VlrDireto(tnomecampo:string;tcampo:string):string;
  function JaFoiLancado(GLista:TStrings):boolean;
  function decodeLinhas(tcampo,tlinha : string):TStrings;
  function queroNumero(tcampo:string):string;
  function PegSum(tcampo,tlinha : string):TStrings;
  function ENumerico(tcampo:string):Boolean;
  function HierarquiaExcel(planilha:ExcelWorkSheet;ultimaLinha:integer):TStrings;
  function PegSubCampos(tcampo:string):TStrings;
const
Letras : array[1..20] of char = ('A','B','C','D','E','F','G','H','I','J',
                                  'K','L','M','N','O','P','Q','R','S','T');


implementation
uses u_dmadofinan;


function PegLista(Lista:TStrings;tcampo:string):string;
var
i,ind : integer;
begin
result := '';
for i := 0 to Lista.Count - 1 do
begin
  result := VlrDireto(tcampo,Lista.Strings[i]);
  if result <> '' then
     break;
end;

end;

function VlrDireto(tnomecampo:string;tcampo:string):string;
var
i,ind : integer;
begin
result := '';
//if Lista.Count < 2 then exit;
tnomecampo := tnomecampo+'=';
ind := Pos(tnomecampo,tcampo);
if ind > 0 then
   begin
   result := tcampo;
   ind := Pos('=',tcampo);
   if ind > 0 then
      delete(result,1,ind);
   end;
end;




function PegCampo(Lista:TStrings):string;
var
i,ind : integer;
begin
result := '';
if VlrDireto('TEMA',Lista.Strings[0]) = '0' then
begin
   if VlrDireto('CAMPO',Lista.Strings[2]) = '0' then
      result := 'QUANT'
   else
      result := 'VALOR';
end
else
if VlrDireto('TEMA',Lista.Strings[0]) = '2' then
begin
   if VlrDireto('CAMPO',Lista.Strings[2]) = '0' then result := '1'; // m.obra
   if VlrDireto('CAMPO',Lista.Strings[2]) = '1' then result := '2'; // insumos
   if VlrDireto('CAMPO',Lista.Strings[2]) = '2' then result := '3';  // materiais
end;


end;




function Codifique(Lista:TStrings):string;
var
slTema,slTabelas,slCampo: TStrings;
iTema,iTabelas,iCampo : integer;
ttema, ttab, tcampo, tnum,tcod,tsetor,tconta : string;
begin
  result := '';
  ttema :=  PegLista(Lista,'TEMA');
  if ttema = '' then
     exit;
  ttab :=  PegLista(Lista,'TAB');
  if ttab = '' then
     exit;
  tcampo :=  PegLista(Lista,'CAMPO');
  if tcampo = '' then
     exit;
  try
  itema    := slstrtoint(ttema);
  itabelas := slstrtoint(ttab);
  iCampo   := slstrtoint(tcampo);
  except
   exit;
  end;
  if (itema = -1) or (itabelas = -1) or (icampo = -1) then exit;
  slTema := CarregaTema;
  slTabelas := CarregaTabelas(slTema.Strings[itema]);
  slCampo := CarregaCampo(slTema.Strings[itema],
                          slTabelas.Strings[itabelas] );


  tnum := PegLista(Lista,'NUM');
  tcod := PegLista(Lista,'CODSER');
  tsetor := PegLista(Lista,'SETOR');


  if tsetor <> '' then
     tsetor := '/'+ SetorDesc(tsetor);

  if tnum <> '' then
     tnum := '/'+ModeloDesc(tnum);
  if tcod <> '' then
        tcod := '['+ServicoDesc(tcod)+']';


  result := slTema.Strings[iTema] +'/'+
      slTabelas.Strings[ITabelas] +'/'+ slCampo.Strings[icampo]
    +tsetor+tnum+tcod;
   tconta := '';
   if  PegLista(Lista,'TIPO') <> '' then
       tconta := tconta + 'TIPO='+PegLista(Lista,'TIPO');
   if  PegLista(Lista,'DEB') <> '' then
       begin
       if tconta <> '' then  tconta := tconta + ',';
       tconta := tconta + 'DEB='+PegLista(Lista,'DEB');
       end;
   if  PegLista(Lista,'CRE') <> '' then
       begin
       if tconta <> '' then  tconta := tconta + ',';
       tconta := tconta + 'CRE='+PegLista(Lista,'CRE');
       end;
   if  PegLista(Lista,'CONTA') <> '' then
       begin
       if tconta <> '' then  tconta := tconta + ',';
       tconta := tconta + 'CONTA='+PegLista(Lista,'CONTA');
       end;
   if  PegLista(Lista,'HIST') <> '' then
       begin
       if tconta <> '' then  tconta := tconta + ',';
       tconta := tconta + 'HIST='+PegLista(Lista,'HIST');
       end;
   if  PegLista(Lista,'TIT') <> '' then
       begin
       if tconta <> '' then  tconta := tconta + ',';
       tconta := tconta + 'TIT='+PegLista(Lista,'TIT');
       end;
   if tconta <> '' then
      tconta := '['+tconta+']';
   result := result + tconta;

end;



function Decodifique(tcampo:string):TStrings;
var
tsubcampo,tcampofiltro : string;
ind:Integer;
slTema,slTabelas,slCampo: TStrings;
begin
  result := TStringList.Create;
  result.Clear;

  tcampofiltro := '';
  // pegue os codigos de filtragem
  Delete(tcampo,1,1); // posicao indicadora = >

  ind := Pos('{',tcampo);
  if ind > 0 then
  begin
     tsubcampo := copy(tcampo,1,(ind-1));
     Delete(tcampo,1,(ind-1));
     tcampofiltro := tcampo;
     tcampo := tsubCampo;
     tsubcampo := '';
  end;

  ind := 1;
  while (tcampo <> '') and (ind > 0 )
  do
   begin
    ind := Pos(';',tcampo);
    if ind > 0 then
    begin
       tsubcampo := copy(tcampo,1,(ind-1));
       Delete(tcampo,1,ind);
    end
    else
    begin
       tsubcampo := tcampo;
       ind := -1;
    end;
    if tsubcampo <> '' then
       result.Add(tsubcampo);
   end;



  // pegue os codigos de filtragem
  if tcampofiltro <> '' then
  begin
     tcampo := tcampofiltro;
     ind := Pos('{',tcampo);
     if ind > 0 then
         Delete(tcampo,1,ind);
     ind := 1;
     while (tcampo <> '') and (pos('}',copy(tcampo,1,1)) = 0) and
         (ind > 0 )
     do
     begin
         ind := Pos(';',tcampo);
         if ind > 0 then
         begin
           tsubcampo := copy(tcampo,1,(ind-1));
           Delete(tcampo,1,ind);
         end
         else
         begin
          ind := Pos('}',tcampo);
          if ind > 0 then
          begin
             tsubcampo := copy(tcampo,1,(ind-1));
             tcampo := '';
          end;

         end;
         if tsubcampo <> '' then
            result.Add(tsubcampo);
     end;
   end;
end;

function CodigoInterno(Lista:TStrings):string;
var
ind : integer;
begin
  result := '';
  if Lista.Count < 1 then exit;
  result := '>';
  for ind := 0 to Lista.Count - 1 do
  begin
     if ind > 2 then break;
     result := result+Lista.Strings[ind]+';';
  end;
  if Lista.Count > 3 then
  begin
     result := result + '{';   //filtros
     for ind := 3 to Lista.Count - 1 do
     begin
        result := result + Lista.Strings[ind]+';';
     end;
     result := result+ '}';
  end;
end;





function CarregaCampo(text1,text2:string):TStrings;
begin
 Result := TStringList.Create;
 result.Clear;
 if (text1 = 'Práticas')   then
   begin
      result.Add('Quantidade');
      result.Add('Valor Bruto');
      exit;
   end;
 if text1 = 'Insumos' then
    begin
      Result.Add('Quantidade');
      Result.Add('Custo ');
      exit;
    end;

 if text1 = 'Serviços Terceiros' then
    begin
      Result.Add('Mão de Obra');
      Result.Add('Insumos/Materiais');
      Result.Add('Outros');
      exit;
    end;

 {if text1 = 'Contabilidade' then
    begin
        Result.Add('Sdo Mov');
       Result.Add('Debitos');
       Result.Add('Créditos');

    exit;
    end;}

end;

function CarregaTabelas(text:string):TStrings;

begin
Result := TStringList.Create;
Result.Clear;
if (text = 'Práticas') then
   begin
      Result.Add('Todas Origens');
      Result.Add('Cooperativa de Produção');
      Result.Add('Cooperativa de Trabalho');
      Result.Add('C.L.T.');
      exit;
   end;
if text = 'Insumos' then
   begin
      Result.Add('Movimento Insumos');
      exit;
   end;
if text = 'Serviços Terceiros' then
   begin
      Result.Add('Aprop. Contab.');
      exit;
   end;
if text = 'Contabilidade' then
   begin
     Result.Add('Movimento Contab');
     exit;
   end;


end;

function CarregaTema:TStrings;
begin
Result := TStringList.Create;
Result.Clear;
Result.Add('Práticas');
Result.Add('Insumos');
Result.Add('Serviços Terceiros');
//Result.Add('Contabilidade');
end;

function slstrtoInt(tcampo:string):integer;
begin
 if trim(tcampo) = '' then
    result := -1
 else
    try
    result := strtoint(tcampo);
    except
     result := -1;
    end;
end;

function QuebreCampos(text:string):TStrings;
var
ind : integer;
tsubcampo : string;
begin
  result := TStringList.Create;
  result.clear;
  if copy(text,1,1) <> '>' then exit;

  ind := 1;
  while ind <> 0 do
  begin
     ind := Pos('>',copy(text,2,(length(text)-1)));
     if ind > 0 then
        begin
           tsubcampo := copy(text,1,ind);
           Delete(text,1,ind);
           result.Add(tsubcampo)
        end
     else
       result.Add(text);
  end;
end;

function CarregaPEmpresa(text:string):TStrings;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;

begin
Result := TStringList.Create;
Result.Clear;
if (text = 'Práticas') or (text = 'Insumos') or (text = 'Serviços Terceiros') then
dmadofinan.AtualQuery('SETORES');
with dmadofinan.qrsetores do
begin
     First;
     while (not eof) do
     begin
          Result.AddObject(FieldbyName('DESCRI').asString,TStringList.Create);
          TStringList(Result.oBjects[Result.Count-1]).Add(FieldbyName('Cod').asString);
       next;
     end;
 end;
end;
function QuandoMudaTema(ItemIndex:Integer;Lista:Tstrings):TStrings;
var
 i : integer;
begin
 result := Lista;
 if result.Count < 1 then
 begin

   exit;
 end;
 if strtoint(VlrDireto('TEMA',Result.Strings[0])) = itemIndex then exit;
 if MessageDlg('Edita Tema?',mtConfirmation,[mbOk],0) <> mroK then exit;
 if ( (itemIndex =3) or (strtoint(VlrDireto('TEMA',Result.Strings[0])) = 3) ) then
 begin
    Result.Strings[2] := 'CAMPO=0';
    while (Result.Count > 3) do
        Result.Delete(3);

 end;
 Result.Strings[0] := 'TEMA='+inttostr(itemIndex);
 Result.Strings[1] := 'TAB='+inttostr(0);

end;


function QuandoMudaTabela(ItemIndex:Integer;Lista:Tstrings):TStrings;
begin
 result := Lista;
 if result.Count < 2 then exit;
 if strtoint(VlrDireto('TAB',Result.Strings[1])) = itemIndex then exit;
 if MessageDlg('Edita Tabelas?',mtConfirmation,[mbOk],0) <> mroK then exit;
 Result.Strings[1] := 'TAB='+inttostr(itemIndex);
end;
function QuandoMudaCampo(ItemIndex:Integer;Lista:Tstrings):TStrings;
begin
 result := Lista;
 if result.Count < 3 then exit;
 if strtoint(VlrDireto('CAMPO',Result.Strings[2])) = itemIndex then exit;
 if MessageDlg('Edita Campos?',mtConfirmation,[mbOk],0) <> mroK then exit;
 Result.Strings[2] := 'CAMPO='+inttostr(itemIndex);
end;





function JaFoiLancado(GLista:TStrings):boolean;
var
i : integer;
Lista:TStrings;
begin
result := false;
for i := 0 to GLista.Count -1 do
  begin
  Lista := Decodifique(GLista.Strings[i]);
  if (Lista.Count > 0) then
        if (VlrDireto('TEMA',Lista.Strings[0]) = '0') and (VlrDireto('TAB',Lista.Strings[0]) = '0') then
      begin
          result := true;
          break;
      end;
  end;
end;

function decodeLinhas(tcampo,tlinha : string):TStrings;
var
ind,ind2, i : integer;
tcampofiltro : string;
tsubcampo : string;
begin
  result := TStringList.Create;
  result.Clear;

  tcampofiltro := '';
  // pegue os codigos de filtragem
  Delete(tcampo,1,1); // posicao indicadora = >
  ind := Pos('/',tcampo);
  if ind <> 0 then
     exit;
  ind := Pos('*',tcampo);
  if ind <> 0 then
      exit;
  ind := Pos('SUM(',tcampo);
  if ind > 0 then
  begin
     result := PegSum(tcampo,tlinha);
     exit;
  end;

  ind := Pos('+',tcampo);
  if ind = 0 then
     exit;
  while (ind > 0) do
  begin
     tsubcampo := copy(tcampo,1,(ind-1));
     Result.add(tsubcampo);
     Delete(tcampo,1,ind);
     ind := Pos('+',tcampo);
  end;
  if tcampo <> '' then
     result.add(tcampo);

  for i := 0 to result.Count - 1 do
  begin
      tcampo := QueroNumero(Result.Strings[i]);
      if tcampo = '' then
      begin
         result.clear;
         break;
      end;
      result.Strings[i] := inttostr((checkstrtoint(tcampo) + checkstrtoint(tlinha)));
  end;

end;

function ENumerico(tcampo:string):Boolean;
var
tam, i : integer;

begin
 result := true;
 tam := length(tcampo);
 i := 0;
 if (tam = 1) and ( PCHAR(tcampo)[i] in ['.',',','-']) then
 begin
    result := false;
    exit;
 end;
 while (i < tam) and (PCHAR(tcampo)[i]  <> #0) do
 begin
    if not ( PCHAR(tcampo)[i] in ['0'..'9','.',',','-']) then
    begin
       result := false;
       break;
    end;
    INC(i,1);
 end;

end;

function queroNumero(tcampo:string):string;
var
ind, ind2 : integer;
tsubcampo : string;
begin
 result := '';
 ind := Pos('R',tcampo);
 if ind = 0 then exit;
 delete(tcampo,1,ind);
 ind2 := Pos('C',tcampo);
 if ind2 = 0 then exit;
 tsubcampo := copy(tcampo,1,(ind2-1));
 ind := Pos('[',tsubcampo);
 if ind = 0 then exit;
 delete(tsubcampo,1,ind);
 ind2 := Pos(']',tsubcampo);
 if ind2 = 0 then exit;
 result := copy(tsubcampo,1,(ind2-1));
end;

function PegSum(tcampo,tlinha : string):TStrings;
var
ind1,ind2, i : integer;
tsubcampo : string;
begin
  result := TStringList.Create;
  result.Clear;
  ind1 := Pos('+',tcampo);
  if ind1 > 0 then
  begin
     while (ind1 > 0) do
     begin
        tsubcampo := copy(tcampo,1,(ind1-1));
        Result.add(tsubcampo);
        Delete(tcampo,1,ind1);
        ind1 := Pos('+',tcampo);
     end;
     if tcampo <> '' then result.add(tcampo);
     result.clear;
     exit;
  end;


  ind1 := Pos('SUM(',tcampo);
  if ind1 = 0 then exit;
  ind1 := Pos('(',tcampo);
  delete(tcampo,1,ind1);
  ind2 := Pos(')',tcampo);
  if ind2 = 0 then exit;
  tsubcampo := copy(tcampo,1,(ind2-1));
  ind1 := Pos(':',tsubcampo);
  if ind1 = 0 then exit;
  tcampo        := queroNumero(copy(tsubcampo,1,ind1-1));
  delete(tsubcampo,1,ind1);
  tsubcampo     := queroNumero(tsubcampo);
  if (tcampo = '') or (tcampo = '') then exit;
  ind1 := checkstrtoint(tcampo) +  checkstrtoint(tlinha);
  ind2 :=   checkstrtoint(tsubcampo) +  checkstrtoint(tlinha);
  if ind1 < ind2 then
  begin
     while (ind2 >= ind1) do
     begin
        Result.Add(inttostr(ind1));
        INC(ind1,1);
     end;
  end
  else
  begin
     while (ind1 >= ind2) do
     begin
        Result.Add(inttostr(ind2));
        INC(ind2,1);
     end;
  end;
end;





function HierarquiaExcel(planilha:ExcelWorkSheet;ultimaLinha:integer):TStrings;
var
objPai : TObjPai;
i,linhas,linhasBrancas,colunasbrancas,numcol : integer;
linhastr, ttipo, ttitulo : string;
subgrupo : TStrings;
begin
  result := TStringList.Create;
  linhas := 1;
  linhasbrancas := 0;
  numcol := 3;
//  ultimalinha := 250;
 with planilha  do
  while (linhas < ultimalinha) and (LinhasBrancas < 20 ) do
  begin
    LinhaStr := IntToStr(linhas);
    colunasbrancas := 0;
    if (Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].HasFormula = true) then
    begin
       ttipo := Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].FormulaR1C1;
       if pos('''',ttipo) <> 0 then
       begin
          INC(linhas);
          continue;
       end;
       if (ptcopy(ttipo,1,1) = '=') then
       begin
          subgrupo := DecodeLinhas(ttipo,LinhaStr);
          if (subGrupo <> nil) and (SubGrupo.Count > 0) then
          begin
             i := Result.IndexOf(linhastr);
             if i <> -1 then
             begin
                objPai := TObjPai(Result.Objects[i]);
                objPai.filhos := true;
                objPai.node := nil;
                Result.Objects[i] := objPai;
             end
             else
             begin
                objPai := TObjPai.Create;
                objPai.pai := '';
                objPai.titulo := trim(Range[Letras[1]+LinhaStr,Letras[1]+LinhaStr].text);
                objPai.filhos := true;
                objPai.node := nil;
                Result.AddObject(LinhaStr,ObjPai);
             end;
             ttitulo := trim(objPai.titulo);
             for i := 0 to SubGrupo.Count - 1 do
             begin
                if trim(Range[Letras[1]+subGrupo.Strings[i],Letras[1]+subGrupo.Strings[i]].text) <> '' then
                begin
                   objPai := TObjPai.Create;
                   ObjPai.pai := LinhaStr;
                   objPai.filhos := false;
                   objPai.node := nil;
                   objPai.titulo := trim(Range[Letras[1]+subGrupo.Strings[i],Letras[1]+subGrupo.Strings[i]].text)+'\'+ttitulo;
                   Result.AddObject(subGrupo.Strings[i],objPai);
                 end;
             end;
          end;
       end
    end
    else
    begin
       if (trim(Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].text) <> '') then
       begin
           ttipo := trim(Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].text);
           if ptcopy(ttipo,1,1) = '>' then
           begin  // pressupoem a referencia a acumulado seja anterior
              if (Result.IndexOf(LinhaStr) = -1) then
              begin
                 objPai := TObjPai.Create;
                 ObjPai.pai := '';
                 objPai.filhos := false;
                 objPai.titulo := trim(Range[Letras[1]+LinhaStr,Letras[1]+LinhaStr].text);
                 Result.AddObject(LinhaStr,objPai);
              end;
           end;

       end
       else
         INC(ColunasBrancas);
    end;

    INC(Linhas,1);
    if colunasBrancas = 6 then
       INC(LinhasBrancas,1)
    else
       LinhasBrancas := 0;

  end;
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



end.
