unit fruncoes_transf_servidor;

interface

implementation




///////////////////////  TRANSFERENCIAS COMECA AQUI
{
Procedure TRansferencia;
var
i , j, ind, indnum, indser, z: integer;
tret : Boolean;
oServ : TREgservico;
//totliq, totbruto, tvlrBruto, tbbValor : double;
BMark ,BMark2 : TBookMark;
tindexName ,tindexName2, ttrab : string;
tactive , tactive2 : boolean;
inicio : TDateTime;
ano,mes,dia : word;
tcentro ,  tsetor , tnum , tcodser, tcod, tsetorfolha, tipomensalista :string;
tinss , tsal: double;
dtaAdiant : TDateTime;
oFerias : TFerias;
oInfoCAD : TObjCLTInfo;
begin

ListaServico.clear;
decodeDate(dtData1.date,ano,mes,dia);
inicio := encodeDate(ano,mes,01);

if (CbTRansferencia.ItemIndex <> 1) then   // só avulsos e tarefeiros

with dmTrab.tblCltAdiant do
begin
  tactive := Active;
  tindexName := Indexname;
  if active = false then active := true;
  bMark := GetBookMark;
  indexname := 'ICADI1';  //
  SetKey;
  fieldbyname('DATA').asDateTime := inicio; // subs(dtos(data),1,6)
  GotoNearest;
  while not(Eof = true) and (CbTRansferencia.ItemIndex <> 1)
    and (formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime) = FormatDateTime('yyyymm',inicio)) do
  begin
      if fieldbyname('TIPO').asString <> 'D' then
      begin
         next;
         continue;
      end;

      tret := true;
      if oPesquisa.Pagina['Geral'] <> nil then
      with oPesquisa.Pagina['Geral']   do
      begin
          for z := 0 to NumLinhas - 1 do
          begin
             if checked[z] and (variavel[z,0] <> '') then
             begin
                if funcao[z] <> nil then
                    tret := ffuncao_filtro(Funcao[z])(oPesquisa.Pagina['Geral'],z,dmTrab.tblCltFolha)
                else
                    tret := TesteIgualdade(variavel[z,0],Campo[z],dmTrab.tblCltFolha);
                if tret = false then break;
             end;
          end;
       end;
       if tret = false then
       begin
        next;
        continue;
       end;

      oInfoCad := CLTInforme(FieldbyName('TRAB').Value);

      if (oinfoCad.demi <> 0) and
         ( oinfoCAd.demi <= FieldbyName('DATA').AsDateTime) then
      begin
        next;
        continue;
      end;

      tsetorfolha := oInfoCad.tsetor;

      tipomensalista := 'D';
      ttrab := '    ';

      if oInfoCad.mensalista then
      begin
         tipomensalista := 'M';
         ttrab := FieldbyName('TRAB').Value;
      end;

      if (oInfoCAd.demi <> 0 ) then
      begin
         tipomensalista := 'W';
         ttrab := FieldbyName('TRAB').Value;
      end;

      ind := ListaServico.IndexOf(tipomensalista+ tsetorfolha+ ttrab);
      if ind = -1 then
      begin
          oserv := TRegServico.Create;
          with oServ do
          begin
            SALARIO := 0;
            ADIANT := 0;
            FGTS := 0;
            FERIAS := 0;
            DECIMO := 0;
            EDUC := 0;
            TERC := 0;
            CUSTOTOT := 0;
            QUANT := 0;
            demi := oInfoCAd.demi;
            Adiantamento := true;
            DataLanc := FieldbyName('DATA').asDateTime;
          end;
          ListaServico.AddObject(tipomensalista+tsetorFOlha+ttrab,oserv);
          ind := ListaServico.IndexOf(tipomensalista+tsetorFolha+ttrab);
      end
      else
          oserv :=  TRegServico(ListaServico.Objects[ind]);

      with oserv  do
      begin
              //
           ADIANT := ADIANT+ fieldbyName('ADIANT').asFloat;

      end;

      ListaServico.objects[ind] := oServ;
      next;
  end;
  active := tactive;
end;




with dmTrab.tblCltFolha do
begin
  tactive := Active;
  tindexName := Indexname;
  if active = false then active := true;
  bMark := GetBookMark;
  indexname := 'ICLOF1';  //
  SetKey;
  fieldbyname('DATA').asDateTime := inicio; // subs(dtos(data),1,6)
  GotoNearest;
  if not (dtData1.date + 5 < UltimodiaMes(dtData1.date))  and (CbTRansferencia.ItemIndex <> 1) then
  while not(Eof = true) and (CbTRansferencia.ItemIndex <> 1)
    and (formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime) = FormatDateTime('yyyymm',inicio)) do
  begin

      if fieldbyname('TIPO').asString <> 'D' then
      begin
         next;
         continue;
      end;

      tret := true;
      if oPesquisa.Pagina['Geral'] <> nil then
      with oPesquisa.Pagina['Geral']   do
      begin
          for z := 0 to NumLinhas - 1 do
          begin
             if checked[z] and (variavel[z,0] <> '') then
             begin
                if funcao[z] <> nil then
                    tret := ffuncao_filtro(Funcao[z])(oPesquisa.Pagina['Geral'],z,dmTrab.tblCltFolha)
                else
                    tret := TesteIgualdade(variavel[z,0],Campo[z],dmTrab.tblCltFolha);
                if tret = false then break;
             end;
          end;
       end;
       if tret = false then
       begin
        next;
        continue;
       end;

      oInfoCad := CLTInforme(FieldbyName('TRAB').Value);
      tsetorfolha := oInfoCad.tsetor;

      tipomensalista := 'D';
      ttrab := '    ';

      if oInfoCad.mensalista then
      begin
         tipomensalista := 'M';
         ttrab := FieldbyName('TRAB').Value;
      end;

      if (oInfoCAd.demi <> 0 ) then
      begin
         tipomensalista := 'W';
         ttrab := FieldbyName('TRAB').Value;
      end;



      ind := ListaServico.IndexOf(tipomensalista+ tsetorfolha+ ttrab+FieldbyName('SETOR').asString +FieldbyName('CENTRO').asString +
                           FieldbyName('QUADRA').asString +
                           FieldbyName('NUM_MOD').asString + FieldbyName('CODSER').asString);
      if ind = -1 then
      begin
          oserv := TRegServico.Create;
          with oServ do
          begin
            SETOR := FieldbyName('SETOR').asString;
            CENTRO := FieldbyName('CENTRO').asString;
            QUADRA := FieldbyName('QUADRA').asString;
            NUMMOD := FieldbyName('NUM_MOD').asString;
            CODSER := FieldbyName('CODSER').asString;
            SALARIO := 0;
            FGTS := 0;
            FERIAS := 0;
            DECIMO := 0;
            EDUC := 0;
            TERC := 0;
            CUSTOTOT := 0;
            QUANT := 0;
            Adiantamento := false;
            demi := oInfoCAd.demi;
            DataLanc := FieldbyName('DATA').asDateTime;
          end;
          ListaServico.AddObject(tipomensalista+tsetorFOlha+ttrab+FieldbyName('SETOR').asString +FieldbyName('CENTRO').asString +
                           FieldbyName('QUADRA').asString +FieldbyName('NUM_MOD').asString + FieldbyName('CODSER').asString,oserv);
          ind := ListaServico.IndexOf(tipomensalista+tsetorFolha+ttrab+FieldbyName('SETOR').asString +FieldbyName('CENTRO').asString +
                           FieldbyName('QUADRA').asString +FieldbyName('NUM_MOD').asString + FieldbyName('CODSER').asString);
      end
      else
          oserv :=  TRegServico(ListaServico.Objects[ind]);

      with oserv  do
      begin
              //
           EDUC  := EDUC+ fieldbyName('EDUC').asFloat;  //
           TERC  := TERC+ fieldbyName('TERC').asFloat;  //
           FGTS := FGTS+ fieldbyName('FGTS').asFloat; //
           SALFAM := SALFAM + fieldbyName('SALFAM').asFloat; //
           INSS := INSS+ fieldbyName('INSS').asFloat; //
           DECIMO := DECIMO+ fieldbyName('DECIMO').asFloat + fieldbyName('FGTS_DEC').asFloat; // + fgts_dec
           FERIAS := FERIAS+ fieldbyName('FERIAS').asFloat + fieldbyName('FGTS_FE').asFloat;   // + fgts_fe
           SALARIO := SALARIO+ fieldbyName('SALARIO').asFloat + fieldbyName('GRATIF').asFloat +
                   FieldByName('VLR_HXA').asFloat + FieldbyName('VLR_HXN').asFloat
                   + FieldbyName('VLR_HXS').asFloat;

           QUANT   :=  QUANT + fieldbyName('QUANT').AsFloat;

           CUSTOTOT :=  (SALARIO + FGTS +  FERIAS  + DECIMO  + EDUC + TERC);
      end;

      ListaServico.objects[ind] := oServ;
      next;

  end;

  // Pesquisa os Tarefeiros
  SetKey;
  fieldbyname('DATA').asDateTime := datatar1.Date; // subs(dtos(data),1,6)
  GotoNearest;
  while not(Eof = true)
    and (FieldbyName('DATA').AsDateTime >= datatar1.Date) and
           (FieldbyName('DATA').AsDateTime <= datatar2.Date)   do
  begin
     if (fieldbyname('TIPO').asString <> 'E')   then
      begin
        next;
        continue;
      end;
      if fieldbyname('SALARIO').asFloat = 0 then
      begin
        next;
        continue;
      end;
      if not((FieldbyName('DATA').AsDateTime >= datatar1.date) and
          (FieldbyName('DATA').AsDateTime <= datatar2.date))        then
      begin
         next;
         continue;
      end;


      tret := true;
      if oPesquisa.Pagina['Geral'] <> nil then
      with oPesquisa.Pagina['Geral']   do
      begin
          for z := 0 to NumLinhas - 1 do
          begin
             if checked[z] and (variavel[z,0] <> '') then
             begin
                if funcao[z] <> nil then
                    tret := ffuncao_filtro(Funcao[z])(oPesquisa.Pagina['Geral'],z,dmTrab.tblCltFolha)
                else
                    tret := TesteIgualdade(variavel[z,0],Campo[z],dmTrab.tblCltFolha);
                if tret = false then break;
             end;
          end;
       end;
       if tret = false then
       begin
        next;
        continue;

       end;
      tsetorfolha := SetorAtual(CLTCADCentro(FieldbyName('TRAB').Value));

      ind := ListaServico.IndexOf('T'+tsetorFolha+FieldbyName('SETOR').asString +FieldbyName('CENTRO').asString +
                           FieldbyName('QUADRA').asString +
                           FieldbyName('NUM_MOD').asString + FieldbyName('CODSER').asString);
      if ind = -1 then
      begin
          oserv := TRegServico.Create;
          with oServ do
          begin
            SETOR := FieldbyName('SETOR').asString;
            CENTRO := FieldbyName('CENTRO').asString;
            QUADRA := FieldbyName('QUADRA').asString;
            NUMMOD := FieldbyName('NUM_MOD').asString;
            CODSER := FieldbyName('CODSER').asString;
            SALARIO := 0;
            FGTS := 0;
            FERIAS := 0;
            DECIMO := 0;
            EDUC := 0;
            TERC := 0;
            CUSTOTOT := 0;
            QUANT := 0;
            DataLanc := FieldbyName('DATA').asDateTime;
          end;
          ListaServico.AddObject('T'+tsetorFolha+FieldbyName('SETOR').asString +FieldbyName('CENTRO').asString +
                           FieldbyName('QUADRA').asString +FieldbyName('NUM_MOD').asString + FieldbyName('CODSER').asString,oserv);
          ind := ListaServico.IndexOf('T'+tsetorFolha+FieldbyName('SETOR').asString +FieldbyName('CENTRO').asString +
                           FieldbyName('QUADRA').asString +FieldbyName('NUM_MOD').asString + FieldbyName('CODSER').asString);
      end
      else
          oserv :=  TRegServico(ListaServico.Objects[ind]);

      with oserv  do
      begin
              //
           EDUC  := EDUC+ fieldbyName('EDUC').asFloat;  //
           TERC  := TERC+ fieldbyName('TERC').asFloat;  //
           FGTS := FGTS+ fieldbyName('FGTS').asFloat; //
           SALFAM := SALFAM + fieldbyName('SALFAM').asFloat; //
           INSS := INSS+ fieldbyName('INSS').asFloat; //
           DECIMO := DECIMO+ fieldbyName('DECIMO').asFloat + fieldbyName('FGTS_DEC').asFloat; // + fgts_dec
           FERIAS := FERIAS+ fieldbyName('FERIAS').asFloat + fieldbyName('FGTS_FE').asFloat;   // + fgts_fe
           SALARIO := SALARIO+ fieldbyName('SALARIO').asFloat +  fieldbyName('GRATIF').asFloat +
                   FieldByName('VLR_HXA').asFloat + FieldbyName('VLR_HXN').asFloat
                   + FieldbyName('VLR_HXS').asFloat;

           QUANT   :=  QUANT + fieldbyName('QUANT').AsFloat;

           CUSTOTOT :=  (SALARIO + FGTS +  FERIAS  + DECIMO  + EDUC + TERC);
      end;


      ListaServico.objects[ind] := oServ;
      next;

  end;

    // Pesquisa os Avulsos
  SetKey;
  fieldbyname('DATA').asDateTime := datatar1.Date; // subs(dtos(data),1,6)
  GotoNearest;
  while not(Eof = true)
    and (FieldbyName('DATA').AsDateTime >= datatar1.Date) and
           (FieldbyName('DATA').AsDateTime <= datatar2.Date)   do
  begin
     if (fieldbyname('TIPO').asString = 'D') or (fieldbyname('TIPO').asString = 'E') then
     begin
       next;
       continue;
     end;
     if fieldbyname('SALARIO').asFloat = 0 then
     begin
       next;
       continue;
     end;
     if not((FieldbyName('DATA').AsDateTime >= datatar1.date) and
          (FieldbyName('DATA').AsDateTime <= datatar2.date))        then
     begin
         next;
         continue;
     end;


      tret := true;
      if oPesquisa.Pagina['Geral'] <> nil then
      with oPesquisa.Pagina['Geral']   do
      begin
          for z := 0 to NumLinhas - 1 do
          begin
             if checked[z] and (variavel[z,0] <> '') then
             begin
                if funcao[z] <> nil then
                    tret := ffuncao_filtro(Funcao[z])(oPesquisa.Pagina['Geral'],z,dmTrab.tblCltFolha)
                else
                    tret := TesteIgualdade(variavel[z,0],Campo[z],dmTrab.tblCltFolha);
                if tret = false then break;
             end;
          end;
       end;
       if tret = false then
       begin
        next;
        continue;
       end;
      tsetorfolha := SetorAtual(CLTAvulsoCentro(FieldbyName('TRAB').Value));
      ind := ListaServico.IndexOf('A'+tsetorfolha+FieldbyName('SETOR').asString +FieldbyName('CENTRO').asString +
                           FieldbyName('QUADRA').asString +
                           FieldbyName('NUM_MOD').asString + FieldbyName('CODSER').asString);
      if ind = -1 then
      begin
          oserv := TRegServico.Create;
          with oServ do
          begin
            SETOR := FieldbyName('SETOR').asString;
            CENTRO := FieldbyName('CENTRO').asString;
            QUADRA := FieldbyName('QUADRA').asString;
            NUMMOD := FieldbyName('NUM_MOD').asString;
            CODSER := FieldbyName('CODSER').asString;
            SALARIO := 0;
            CUSTOTOT := 0;
            QUANT := 0;
            DataLanc := FieldbyName('DATA').asDateTime;
          end;
          ListaServico.AddObject('A'+tsetorFOlha+FieldbyName('SETOR').asString +FieldbyName('CENTRO').asString +
                           FieldbyName('QUADRA').asString +FieldbyName('NUM_MOD').asString + FieldbyName('CODSER').asString,oserv);
          ind := ListaServico.IndexOf('A'+tsetorFolha+FieldbyName('SETOR').asString +FieldbyName('CENTRO').asString +
                           FieldbyName('QUADRA').asString +FieldbyName('NUM_MOD').asString + FieldbyName('CODSER').asString);
      end
      else
          oserv :=  TRegServico(ListaServico.Objects[ind]);

      with oserv  do
      begin
              //
           SALARIO := SALARIO+ fieldbyName('SALARIO').asFloat +
                   FieldByName('VLR_HXA').asFloat + FieldbyName('VLR_HXN').asFloat
                   + FieldbyName('VLR_HXS').asFloat;

           QUANT   :=  QUANT + fieldbyName('QUANT').AsFloat;

           CUSTOTOT :=  SALARIO;
      end;


      ListaServico.objects[ind] := oServ;
      next;

  end;



  indexName := tindexName;
  GotoBookMark(BMArk);
  FreeBookMark(BMArk);
  active := tactive;

end;


// os encargos das fférias será lancado por aqui
if (CbTRansferencia.ItemIndex = 1) then exit;  // só avulsos e tarefeiros

 with QrcltFolha do
 begin
     Params.CreateParam(ftDate,'PDATA1',ptunKnown);
     Params.CreateParam(ftDate,'PDATA2',ptunKnown);
     Params.CreateParam(ftString,'PCOD',ptunKnown);
     with SQL do
     begin
         Clear;
         Add('Select  SUM(SALARIO) as tsaL ,SUM(VLR_HXA) as thxa, SUM(VLR_HXN) as tHXN,  SUM(VLR_HXS) as thxs , SUM(INSS) as totinss , SUM(SALFAM) as totsalfam');
         Add('   FROM CLTFOLHA');
         Add(' where ');
         Add(' ( DATA BETWEEN :PDATA1 and :PDATA2)');
         Add(' and ( TRAB =  :PCOD) and ( TIPO =  ''D'')');
     end;
     prepare;
 end;

with dmtrab.tblFerias do
begin
//ativar
 active := true;
 IndexName := 'IRFER4';
 IndexDefs.Update;
 SetKey;
 FieldbyName('GOZO_INI').AsDateTime := inicio;
 GoToNearest;
 while not(Eof = true) and (FormatDateTime('yyyymm',FieldbyName('GOZO_INI').AsDateTime) = FormatDateTime('yyyymm',inicio))
 do
 begin
  tcod := fieldbyname('COD').asString;
  with QrCltFolha do
  begin
    ParambyName('PData1').AsDateTime := Inicio;
    ParambyName('PData2').AsDateTime := ultimodiames(dtData1.date);
    ParambyName('PCOD').AsString := tcod;
    active := true;
  end;
  tinss := 0;
  tsal := 0;
  if not QrcltFolha.eof then
  begin
     if not QrCltFolha.FieldbyName('TOTINSS').isnull then
        tinss :=  QrCltFolha.FieldbyName('TOTINSS').asFloat;
    if  QrCltFolha.FieldbyName('TSal').isnull and QrCltFolha.FieldbyName('thxa').isnull and
        QrCltFolha.FieldbyName('Thxn').isnull and QrCltFolha.FieldbyName('thxs').isnull then
    begin
       tsal := 0;
    end
    else
    begin
       tsal :=   QrCltFolha.FieldbyName('tsal').value + QrCltFolha.FieldbyName('thxa').Value + QrCltFolha.FieldbyName('thxn').value +
                 QrCltFolha.FieldbyName('thxs').value;
       if QrCltFolha.FieldbyName('TOTSALFAM').value <> 0 then  ShowMessage('Erro calc.Salfam Folha');
     end;
  end;
  QrCltFolha.active := false;
  oFerias := TFerias.create;
  with oFerias do
  begin
      VALOR := FieldbyName('VLR').value + FieldbyName('TERCVLR').value;
      INSS := CalcINSS(ultimodiames(dtData1.date),(VALOR+tsal)) - tinss;
      edit;
      fieldbyname('INSS').Value := INSS;
      post;
  end;
  oFerias.Free;
  tcentro := SetorAtual(CLTCADCentro(FieldbyName('COD').Value));
  tsetor  := SetorAtual(tcentro);
  tnum  :=  ModeloCod('PAGTO ENCARGOS SOCIAIS');
  tcodser :=    ServicoCod('FERIAS');
  ind := ListaServico.IndexOf('X'+tsetor+tcentro+'   '+tnum+tcodser);
  if ind = -1 then
  begin
     oserv := TRegServico.Create;
     with oServ do
     begin
         SETOR := tsetor ;
         CENTRO := tcentro;
         QUADRA := '';
         NUMMOD := tnum;
         CODSER := tcodser;
         SALARIO := 0;
         INSS := 0;
         TERC := 0;
         SALFAM := 0;
         CUSTOTOT := 0;
         QUANT := 0;
     end;
     ListaServico.AddObject('X'+tsetor+tcentro+'   '+tnum+tcodser ,oserv);
     ind := ListaServico.IndexOf('X'+tsetor+tcentro+'   '+tnum+tcodser);
  end
  else
     oserv :=  TRegServico(ListaServico.Objects[ind]);

  with oserv  do
  begin
       SALARIO := SALARIO + FieldbyName('VLR').value + FieldbyName('TERCVLR').value;
       INSS :=  INSS+  FieldbyName('INSS').value;
       if  not FieldbyName('TERC').isnull then
          TERC :=  TERC + FieldbyName('TERC').value;
       if  not FieldbyName('SALFAM').isnull then
           SALFAM :=  SALFAM + FieldbyName('SALFAM').value;
       CUSTOTOT :=  SALARIO;
  end;

  ind := ListaServico.IndexOf('Z'+tsetor+tcentro+'   '+tnum+tcodser);
  if ind = -1 then
  begin
      oserv := TRegServico.Create;
      with oServ do
      begin
          SETOR := tsetor ;
          CENTRO := tcentro;
          QUADRA := '';
          NUMMOD := tnum;
          CODSER := tcodser;
          FGTS := 0;
          SALARIO := 0;
          CUSTOTOT := 0;
          QUANT := 0;
      end;
      ListaServico.AddObject('Z'+tsetor+tcentro+'   '+tnum+tcodser ,oserv);
      ind := ListaServico.IndexOf('Z'+tsetor+tcentro+'   '+tnum+tcodser);
  end
  else
     oserv :=  TRegServico(ListaServico.Objects[ind]);
  with oserv  do
  begin
     FGTS := FGTS + FieldbyName('FGTS').value;
     SALARIO := SALARIO + FieldbyName('VLR').value + FieldbyName('TERCVLR').value;
     CUSTOTOT :=  SALARIO;
  end;
  next;
 end;
 active := false;
end;

// Desdobramento do Relatorio (deve ser comum para as 3 oriens de Mao de Obra

END;


Procedure TFrmRelCLT.TRansfDemitidos;
var
i , j, ind, indnum, indser, z, depende: integer;
tret : Boolean;
oServ : TREgservico;
//totliq, totbruto, tvlrBruto, tbbValor : double;
BMark ,BMark2,bMark_ad : TBookMark;
tindexName ,tindexName2, tindexName_ad, ttipoDemi : string;
tactive , tactive2,tactive_ad  : boolean;
inicio, tfim : TDateTime;
ano,mes,dia, ano2,mes2,dia2 : word;
nper : integer;
tcentro ,  tsetor , tnum , tcodser, tcod, tsetorfolha, ttrab :string;
tinss , tsal, tsalbase, totdecimo, tadiant: double;
oFerias : TFerias;
oInfoCAD : TObjCLTInfo;
TotFerias, FeriasProp, TercFerias , tsalmed , TotMulta, DecimoAviso: double;
//ListaFerias : TList:
tnovadata, tinicioAquis, tDemi , tadmi: TDateTime;
contferias : integer;
contaviso : integer;
objResc : TobjRescisao;
MeioMes : integer;

begin
//ListaFerias := Tlist.Create;
ListaServico.clear;
ListaRescisao.Clear;

decodeDate(dtData1.date,ano,mes,dia);
inicio := encodeDate(ano,mes,01);
{
with dmTrab.tblCltFolha do
begin
  tactive := Active;
  tindexName := Indexname;
  if active = false then active := true;
  bMark := GetBookMark;
  indexname := 'ICLOF2';  //
  indexDefs.Update;
end;

with dmTrab.tblCLTADIANT do
begin
  tactive_ad := Active;
  tindexName_Ad := Indexname;
  if active = false then active := true;
  bMark_ad := GetBookMark;
  indexname := 'ICADI2';  //
end;

with dmTrab.tblCLTCAD do
begin
 tactive2 := Active;
 tindexName2 := Indexname;
 if active = false then active := true;
 bMark2 := GetBookMark;
 indexname := 'ICLTC1';
 indexDefs.Update;
 first;
 while not eof do
 begin

  if (FieldbyName('DEMI').isnull) then
  begin
     next;
     continue;
  end;
  if (formatDateTime('yyyymm',FieldbyName('DEMI').AsDateTime) <> FormatDateTime('yyyymm',oAtualFOlha.inicio) ) then
  begin
     next;
     continue;
  end;
  if (not FieldbyName('ADMI').isnull) and  ( FieldbyName('ADMI').asDatetime >= oAtualFOlha.fim) then
  begin
     next;
     continue;
  end;

  tsetorfolha := SetorAtual(FieldbyName('GLECAD').asString);
  tcentro := FieldbyName('GLECAD').asString;
  ttrab := FieldbyNAme('CODCAD').asString;
  tdemi := FieldbyName('DEMI').asDateTime;
  tadmi := FieldbyName('ADMI').asDateTime;
  ttipoDemi := FieldByName('TIPODEMI').asString;
  tsetor := tsetorfolha;

  objresc := TObjRescisao.Create;

  with objResc do begin
    COD := ttrab;
    NOME := FieldByName('NOMECAD').asString;
    SETOR := tsetorfolha;
    Demi := tdemi;
    TipoDemi := ttipodemi;
    Admi := tadmi;
    PIS  := fieldbyname('inscpis').asstring;
    CTPS :=  fieldbyname('carttrab').asstring;
    SERIE:=    fieldbyname('serie').asstring;
    CPF   := fieldbyname('cpf').asstring;
    MAE  :=  fieldbyname('MAE').asstring;
    CBO :=  fieldbyname('CBO').asstring;
    CATEGORIA := fieldbyname('CATEGORIA').asstring;
    NASC  :=  fieldbyname('NASC').asDatetime;
    OPCAO  :=  fieldbyname('OPCAO').asDatetime;
    ANOSINDZ := VerifiqueAnosIndez(admi,opcao);
    nfilhos := Pesquise_Dep(ttrab,tdemi);
  end;


  decodedate(tdemi,ano2,mes2,dia2);
  objresc.DIASDEMI := dia2;


   if Fieldbyname('SALRESC').asFloat <> 0 then
   begin
      tsalbase :=  Fieldbyname('SALRESC').asFloat;
      tsalmed := tsalbase;
   end
   else
   begin
      tsalbase := PtRound( CalcSalBase(FieldbyName('CODCAD').asString, fieldbyname('SALBASE').asFloat,
         FieldbyName('ADMI').asDateTime,FieldbyName('DEMI').asDateTime),2);
      tsalmed := CalcSalMedio(FieldbyName('CODCAD').asString,
           UmAnoaMenos(FieldbyName('DEMI').asDateTime)+1,
          FieldbyName('DEMI').asDateTime,tsalbase  ) + tsalbase;
   end;

   objresc.salbase := tsalbase;
   objresc.salmed := tsalmed;

   if objresc.ANOSINDZ > 0 then
      objresc.VL_INDEN := ptround(tsalmed * objresc.ANOSINDZ,2)
   else
      objresc.VL_INDEN := 0;

   objresc.gratif := 0;

  with dmTrab.tblCltFolha do
  begin
    IndexName := 'ICLOF2';
    IndexDefs.Update;
    SetKey;
    fieldbyname('DATA').asDateTime := inicio; // subs(dtos(data),1,6)
    fieldbyname('TRAB').asString := dmTrab.tblCLTCAD.FieldbyName('CODCAD').asString;
    GotoNearest;
    tinss := 0;
    tsal := 0;
    while not(Eof = true)
     and (formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime) = FormatDateTime('yyyymm',inicio) )
     and (fieldbyname('TRAB').asString = dmTrab.tblCLTCAD.FieldbyName('CODCAD').asString) do
    begin

      if fieldbyname('TIPO').asString <> 'D' then
      begin
         next;
         continue;
      end;

      ind := ListaServico.IndexOf('D'+ tsetorfolha+ fieldbyname('TRAB').asString+FieldbyName('SETOR').asString +FieldbyName('CENTRO').asString +
                           FieldbyName('QUADRA').asString +
                           FieldbyName('NUM_MOD').asString + FieldbyName('CODSER').asString);
      if ind = -1 then
      begin
          oserv := TRegServico.Create;
          with oServ do
          begin
            SETOR := FieldbyName('SETOR').asString;
            CENTRO := FieldbyName('CENTRO').asString;
            QUADRA := FieldbyName('QUADRA').asString;
            NUMMOD := FieldbyName('NUM_MOD').asString;
            CODSER := FieldbyName('CODSER').asString;
            SALARIO := 0;
            FGTS := 0;
            FERIAS := 0;
            DECIMO := 0;
            EDUC := 0;
            TERC := 0;
            CUSTOTOT := 0;
            QUANT := 0;
            Demi  := tdemi;
            TipoDemi := ttipodemi;
            Admi := tadmi;

          end;
          ListaServico.AddObject('D'+tsetorFOlha+fieldbyname('TRAB').asString+FieldbyName('SETOR').asString +FieldbyName('CENTRO').asString +
                           FieldbyName('QUADRA').asString +FieldbyName('NUM_MOD').asString + FieldbyName('CODSER').asString,oserv);
          ind := ListaServico.IndexOf('D'+tsetorFolha+fieldbyname('TRAB').asString+FieldbyName('SETOR').asString +FieldbyName('CENTRO').asString +
                           FieldbyName('QUADRA').asString +FieldbyName('NUM_MOD').asString + FieldbyName('CODSER').asString);
      end
      else
          oserv :=  TRegServico(ListaServico.Objects[ind]);

      with oserv  do
      begin
           EDUC  := EDUC+ fieldbyName('EDUC').asFloat;  //
           TERC  := TERC+ fieldbyName('TERC').asFloat;  //
           FGTS := FGTS+ fieldbyName('FGTS').asFloat; //
           SALFAM := SALFAM + fieldbyName('SALFAM').asFloat; //
           INSS := INSS+ fieldbyName('INSS').asFloat; //
           DECIMO := DECIMO+ fieldbyName('DECIMO').asFloat + fieldbyName('FGTS_DEC').asFloat; // + fgts_dec
           FERIAS := FERIAS+ fieldbyName('FERIAS').asFloat + fieldbyName('FGTS_FE').asFloat;   // + fgts_fe
           SALARIO := SALARIO+ fieldbyName('SALARIO').asFloat + fieldbyName('GRATIF').asFloat +
                   FieldByName('VLR_HXA').asFloat + FieldbyName('VLR_HXN').asFloat
                   + FieldbyName('VLR_HXS').asFloat;

           QUANT   :=  QUANT + fieldbyName('QUANT').AsFloat;

           CUSTOTOT :=  (SALARIO + FGTS +  FERIAS  + DECIMO  + EDUC + TERC);
      end;
      ListaServico.objects[ind] := oServ;

      with objResc  do
      begin
         DIAS := DIAS +  fieldbyName('HX').asFloat;
         HORAS := HORAS + FieldByName('HXA').asFloat+ FieldByName('HXN').asFloat;
         VLRHORAS := VLRHORAS + FieldByName('VLR_HXA').asFloat+ FieldByName('VLR_HXN').asFloat;;
         DOMINGOS := DOMINGOS + FieldByName('HXS').asFloat;
         VLRDOMINGOS := VLRDOMINGOS + FieldByName('VLR_HXS').asFloat;
         GRATIF :=  GRATIF + fieldbyName('GRATIF').asFloat;
         SALFAM := SALFAM + fieldbyName('SALFAM').asFloat; // ????
         INSS := INSS+ fieldbyName('INSS').asFloat; //
         SALARIO := SALARIO+ fieldbyName('SALARIO').asFloat;//+ fieldbyName('GRATIF').asFloat;
         IRFONTE := IRFONTE+ fieldbyName('IRFONTE').asFloat;
      end;


      next;
    end;


   end;










   tinicioAquis := FieldbyName('ADMI').asDAteTime;

   tNovadata := NovaDataAquis(FieldbyName('CODCAD').asString,FieldbyName('ADMI').asDAteTime);
   totferias := 0;
   feriasprop := 0;
   tercFerias := 0;
   contferias := 0;
   totMulta := 0;
   DecimoAviso := 0;
   if FieldbyName('AVISO').asString = 'X' then
   begin
     ContAviso := 1;

   end
   else
     ContAviso := 0;

    //data do aviso
   objResc.Aviso := (FieldbyName('DEMI').asDateTime - 29);


   if (not FieldbyName('VLRFGTS').isnull) then  TotMulta := ptTruncRound(FieldbyName('VLRFGTS').asFloat/2,2);

   if (ttipoDemi <> 'I1') then   totMulta := 0;  // antigo 'A'

   while (tNovadata <= FieldbyName('DEMI').asDateTime) do
   begin
       if contferias > 0 then
          TotFerias := TotFerias + (2 * tsalmed)
       else
          totFerias := TOtFerias + tsalmed;
       tinicioAquis := tnovadata + 1;
       tnovadata := UmAnoaMais(tinicioAquis)-1;
   end;
   meioMes := 15;
   if (tNovadata > FieldbyName('DEMI').asDateTime) or (contaviso > 0) then
   begin
       decodedate(FieldbyName('DEMI').asDateTime,ano,mes,dia);
       if mes = 2 then MeioMes := 14;
       decodedate(tinicioAquis,ano2,mes2,dia2);
       nper := ContAviso + ((ano - ano2) * 12);
       nper := nper + (mes - mes2);
       if (dia < dia2) then
       begin
          if ((dia - dia2 )-1) < (meioMes * -1) then
              nper := nper - 1;
       end
       else
       if (((dia - dia2)+1) >= MeioMes) then
       begin
           if trunc(objresc.dias/8) >= MeioMes then
               nper := nper + 1;
       end;
       FeriasProp := ptRound((tsalmed * nper)/12,2);
   end;
   tercFerias := PtRound((totFerias + FeriasProp)/3,2);


  if  (ttipoDemi = 'H ') then
  begin
     TotFerias := 0;
     FeriasProp := 0;
     TercFerias := 0;
  end;
  if  (ttipoDemi = 'J ') then
  begin
     DecodeDate(FieldbyName('ADMI').asDateTime,ano2,mes2,dia2);
     DecodeDate(FieldbyName('DEMI').asDateTime,ano,mes,dia);
     if ((ano - ano2) = 0) and
        (nper < 12) then
     begin
       TotFerias := 0;
       FeriasProp := 0;
       TercFerias := 0;
     end;
 end;

 with objResc do begin
  FERIAS := TOTFERIAS;
  FERIASTERC := tercFerias;
  MMFERIASPROP := nper;
 end;
 objResc.FERIASPROP := FeriasProp;

   // Lança Férias, (Férias, Pro



  if totFerias > 0 then
  begin  // Ferias vencidas pagas na rescisao
    tnum  :=  ModeloCod('PAGTO ENCARGOS');
    tcodser :=    ServicoCod('FERIAS');
    ind := ListaServico.IndexOf('A'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    if ind = -1 then
    begin
        oserv := TRegServico.Create;
        with oServ do
        begin
           SETOR := tsetor ;
           CENTRO := tcentro;
           QUADRA := '';
           NUMMOD := tnum;
           CODSER := tcodser;
           SALARIO := 0;
           INSS := 0;
           TERC := 0;
           SALFAM := 0;
           CUSTOTOT := 0;
           QUANT := 0;
           Demi  := tdemi;
           TipoDemi := ttipoDemi;
           Admi := tadmi;

        end;
        ListaServico.AddObject('A'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser,oServ);
        ind := ListaServico.IndexOf('A'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    end
    else
       oserv :=  TRegServico(ListaServico.Objects[ind]);

    with oserv  do
    begin
        SALARIO := SALARIO + totFerias;
         CUSTOTOT :=  SALARIO;
    end;
    ListaServico.Objects[ind] := oServ;
  end;

  if FeriasProp > 0 then
  begin  // Ferias Proporcionais
    tnum  :=  ModeloCod('PAGTO ENCARGOS');
    tcodser :=    ServicoCod('FERIAS');
    ind := ListaServico.IndexOf('B'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    if ind = -1 then
    begin
        oserv := TRegServico.Create;
        with oServ do
        begin
           SETOR := tsetor ;
           CENTRO := tcentro;
           QUADRA := '';
           NUMMOD := tnum;
           CODSER := tcodser;
           SALARIO := 0;
           INSS := 0;
           TERC := 0;
           SALFAM := 0;
           CUSTOTOT := 0;
           QUANT := 0;
           Demi  := FieldbyName('DEMI').asDateTime;
           TipoDemi := FieldbyName('TIPODEMI').asString;
           Admi := tadmi;
        end;
        ListaServico.AddObject('B'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser,oServ);
        ind := ListaServico.IndexOf('B'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    end
    else
       oserv :=  TRegServico(ListaServico.Objects[ind]);

    with oserv  do
    begin
        SALARIO := SALARIO + FeriasProp;
         CUSTOTOT :=  SALARIO;
    end;
    ListaServico.Objects[ind] := oServ;
  end;

  if TercFerias > 0 then
  begin  // Terc Sobre Ferias  pagas na rescisao
    tnum  :=  ModeloCod('PAGTO ENCARGOS');
    tcodser :=    ServicoCod('FERIAS');
    ind := ListaServico.IndexOf('C'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    if ind = -1 then
    begin
        oserv := TRegServico.Create;
        with oServ do
        begin
           SETOR := tsetor ;
           CENTRO := tcentro;
           QUADRA := '';
           NUMMOD := tnum;
           CODSER := tcodser;
           SALARIO := 0;
           INSS := 0;
           TERC := 0;
           SALFAM := 0;
           CUSTOTOT := 0;
           QUANT := 0;
           Demi  := tdemi;
           TipoDemi := ttipodemi;
           Admi := tadmi;

        end;
        ListaServico.AddObject('C'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser,oServ);
        ind := ListaServico.IndexOf('C'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    end
    else
       oserv :=  TRegServico(ListaServico.Objects[ind]);

    with oserv  do
    begin
        SALARIO := SALARIO + TercFerias;
         CUSTOTOT :=  SALARIO;
    end;
    ListaServico.Objects[ind] := oServ;
  end;


  // Calculo de Decimo Terceiro
  totDecimo := 0;

  nper := NPeridoDecimo(FieldbyName('ADMI').asDateTime,tdemi,fieldbyname('CODCAD').asString);

  if nper > 0 then
  begin
     DECODEDATE(tdemi,ano,mes,dia);
     tadiant := VlrAdiantDecimo(EncodeDate(ano,01,01),tdemi,fieldbyname('CODCAD').asString);
     totdecimo :=  ptRound( (( nper * tsalmed) / 12 ),2);
     if ContAviso > 0 then
     begin
       DecimoAviso :=  ptRound( ( tsalmed/ 12 ),2);
     end;
     if tadiant > 0 then
         totdecimo := totdecimo - tadiant;
     if totdecimo < 0 then
        totdecimo := 0;
  end;
  if  (ttipoDemi = 'H ') then
  begin
     TotDecimo := 0;
     DecimoAviso := 0;
  end;

  with objResc do begin
    DECIMO    := totDecimo;
    NPERDEC := nper;
    ADIANTDEC := tAdiant;
    AVISODEC := DecimoAviso;
    INSS_DEC :=    CalcInss(FieldbyName('DEMI').asFloat,TotDecimo);
 end;
// objresc.AVISOINDZ




  if TotDecimo > 0 then
  begin  // Decimo Pago na Rescisão
    tnum  :=  ModeloCod('PAGTO ENCARGOS');
    tcodser :=    ServicoCod('DECIMO');
    ind := ListaServico.IndexOf('E'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    if ind = -1 then
    begin
        oserv := TRegServico.Create;
        with oServ do
        begin
           SETOR := tsetor ;
           CENTRO := tcentro;
           QUADRA := '';
           NUMMOD := tnum;
           CODSER := tcodser;
           SALARIO := 0;
           INSS := 0;
           TERC := 0;
           SALFAM := 0;
           CUSTOTOT := 0;
           QUANT := 0;
           Demi  := tdemi;
           TipoDemi := ttipodemi;

        end;
        ListaServico.AddObject('E'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser,oServ);
        ind := ListaServico.IndexOf('E'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    end
    else
       oserv :=  TRegServico(ListaServico.Objects[ind]);

    with oserv  do
    begin
        SALARIO := SALARIO + TotDecimo;
        FGTS    := FGTS  + ptTruncRound(((CalcFGts(FieldbyName('DEMI').AsDateTime)/100)*TotDecimo),2);
        INSS    := INSS  +  CalcInss(FieldbyName('DEMI').asFloat,TotDecimo);
        TERC    := TERC + ptTruncROUND(TotDecimo * 0.002,2);
        CUSTOTOT :=  SALARIO;
    end;
  end;
  if DecimoAviso > 0 then
  begin  // DecimodoAviso Pago na Rescisão
    tnum  :=  ModeloCod('ENCARGOS SOCIAIS');
    tcodser :=    ServicoCod('AVISO PREVIO');
    ind := ListaServico.IndexOf('H'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    if ind = -1 then
    begin
        oserv := TRegServico.Create;
        with oServ do
        begin
           SETOR := tsetor ;
           CENTRO := tcentro;
           QUADRA := '';
           NUMMOD := tnum;
           CODSER := tcodser;
           SALARIO := 0;
           INSS := 0;
           TERC := 0;
           SALFAM := 0;
           CUSTOTOT := 0;
           QUANT := 0;
           Demi  := tdemi;
           TipoDemi := ttipodemi;

        end;
        ListaServico.AddObject('H'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser,oServ);
        ind := ListaServico.IndexOf('H'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    end
    else
       oserv :=  TRegServico(ListaServico.Objects[ind]);

    with oserv  do
    begin
        SALARIO := SALARIO + DecimoAviso;
        FGTS    := FGTS  + ptTruncRound(((CalcFGts(FieldbyName('DEMI').AsDateTime)/100)*DecimoAviso),2);
        CUSTOTOT :=  SALARIO;
    end;
  end;

  if ContAviso > 0 then
  begin  // Aviso Indenizadoo
    tnum  :=  ModeloCod('ENCARGOS SOCIAIS');
    tcodser :=    ServicoCod('AVISO PREVIO');
    ind := ListaServico.IndexOf('F'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    if ind = -1 then
    begin
        oserv := TRegServico.Create;
        with oServ do
        begin
           SETOR := tsetor ;
           CENTRO := tcentro;
           QUADRA := '';
           NUMMOD := tnum;
           CODSER := tcodser;
           SALARIO := 0;
           INSS := 0;
           TERC := 0;
           SALFAM := 0;
           CUSTOTOT := 0;
           QUANT := 0;
           Demi  := tdemi;
           TipoDemi := ttipodemi;
           Admi := tadmi;

        end;
        ListaServico.AddObject('F'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser,oServ);
        ind := ListaServico.IndexOf('F'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    end
    else
       oserv :=  TRegServico(ListaServico.Objects[ind]);

    with oserv  do
    begin
        SALARIO := SALARIO + tSalMed;
        FGTS    := FGTS  + ptTruncRound(((CalcFGts(FieldbyName('DEMI').AsDateTime)/100)*tSalMed),2);
        CUSTOTOT :=  SALARIO;
    end;
    objResc.AVISOINDZ  := tsalMed;
  end
  else
     objResc.AVISOINDZ  := 0;


  //Multa FGTS
  if TotMulta > 0 then
  begin  // Aviso Indenizadoo
    tnum  :=  ModeloCod('ENCARGOS SOCIAIS');
    tcodser :=    ServicoCod('MULTA RESC.');
    ind := ListaServico.IndexOf('G'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    if ind = -1 then
    begin
        oserv := TRegServico.Create;
        with oServ do
        begin
           SETOR := tsetor ;
           CENTRO := tcentro;
           QUADRA := '';
           NUMMOD := tnum;
           CODSER := tcodser;
           SALARIO := 0;
           INSS := 0;
           TERC := 0;
           SALFAM := 0;
           CUSTOTOT := 0;
           QUANT := 0;
           Demi  := tdemi;
           TipoDemi := ttipodemi;
           Admi := tadmi;

        end;
        ListaServico.AddObject('G'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser,oServ);
        ind := ListaServico.IndexOf('G'+tsetorFolha+ttrab+tcentro+'   '+tnum+tcodser);
    end
    else
       oserv :=  TRegServico(ListaServico.Objects[ind]);

    with oserv  do
    begin
        SALARIO := SALARIO + TotMulta;
        CUSTOTOT :=  SALARIO;
    end;

    objResc.MULTAFGTS  := TotMulta;

  end;

   DecodeDate(tdemi,ano,mes,dia);
  if tdemi > DtaPagQuinzena(EncodeDate(ano,mes,15)) then
  with dmTrab.tblCLTADIANT do
  begin
     SetKey;
     fieldbyname('TRAB').asString := objresc.COD;
     fieldbyname('DATA').asDateTime := tdemi; // subs(dtos(data),1,6)
     GotoNearest;
     while not(Eof = true)
      and (fieldbyname('TRAB').asString = objresc.COD)
      and (formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime) = FormatDateTime('yyyymm',tdemi)) do
     begin

      if fieldbyName('ADIANT').asFloat = 0 then
      begin
         next;
         continue;
      end;
      objresc.ADIANT := objresc.ADIANT + fieldbyname('ADIANT').asFloat;
      next;
     end;

  end;

  // outra alternativa viável para SALFAM do demitido

  ListaRescisao.AddObject(objresc.COD,objresc);





  next;
 end;
 active := false;

end;


with dmTRab.tblCLTFOLHA do
begin
  indexName := tindexName;
  GotoBookMark(BMArk);
  FreeBookMark(BMArk);
  active := tactive;
end;

with dmTRab.tblCLTAdiant do
begin
  indexName := tindexName_ad;
  GotoBookMark(BMArk_ad);
  FreeBookMark(BMArk_ad);
  active := tactive_ad;
end;


// Desdobramento do Relatorio (deve ser comum para as 3 oriens de Mao de Obra

END;






procedure TFrmRelCLT.sbTransfereClick(Sender: TObject);
// fazer as transferencias

var
tativo, tativo_DetalheCentro, tativo_Detalhe1 , tret: boolean;
ttipo : integer;
i,ind,ind1,j, ind2 : integer;
velhoCursor : TCursor;
objAux : TObjAux;
oServ : TRegServico;
tdatapadrao : TDateTime;
TMOV_ID, z : INTEGER;
oldBeforePGRC,oldBeforeFIN,oldBeforeCentro : TDataSetNotifyEvent;
totadiant, tadiant : double;
tsetor, ttrab : string;
mselecao : TGridRect;
begin

{

 if ListaServico.Count < 1 then    exit;
 if ListaTRansf.Count < 1 then    exit;
 If ExisteForm(TFrmFiltropgrc,FrmFiltropgrc) then
 begin
   ShowMessage('Feche Primeiro o Filtro PAGAMENTO');
   exit;
 end;
 If ExisteForm(TFrmfILTROfINAN,FrmFiltroFinan) then
 begin
   ShowMessage('Feche Primeiro o Filtro Financeiro');
   exit;
 end;
 if (rbRelatorio.ItemIndex <> 8) and (rbRelatorio.ItemIndex <> 10) then
  begin
    sbTransfereDemi;
    exit;
 end;


 dmtrab.tblCLTFOLHA.active := false;
 dmtrab.tblCLTCAD.active := false;





  Screen.Cursor := CRHourGlass;

  with dmFinan do
  begin
    dsPagar.DataSet.active := false;
    dsMestre.DataSet.active := false;
    dsCentros.DataSet.active := false;
    if OMestre.Otable.Active = true then   OMestre.Otable.Active := false;
    if ODEtalhe1.Otable.Active = true then ODEtalhe1.Otable.Active := false;
    if ODEtalheCentro.Otable.Active = true then ODEtalheCentro.Otable.Active := false;
    dmtrab.tblCtaCentro.active := false;
  end;




  try
  with dmTRab do
  begin
      with TblMov_PgRc do
      begin
        oldBeforePGRC := BeforePost;
        BeforePost := tblMovFinBeforePost;
        active := true;
        indexname := 'IPGRC1';
        indexdefs.update;
      end;
      with tblMov_Fin do
      begin
        oldBeforeFIN := BeforePost;
        BeforePost := tblMovFinBeforePost;
        active := true;
        indexname := 'IFIN6';
        indexdefs.update;
      end;
      with tblCentro do
      begin
        oldBeforeCentro := BeforePost;
        BeforePost := tblCtaCentroBeforePost;
        active := true;
        indexname := 'ICTAC4';
        indexdefs.update;
      end;

      if cbTRansferencia.ItemIndex = 1 then   tdatapadrao := dtdata1.DateTime
      else
      begin
        if not (dtData1.date + 5 < UltimodiaMes(dtData1.date)) then
           tdatapadrao :=  ultimodiames(dtdata1.DateTime)
        else
           tdatapadrao :=  dtdata1.DateTime;
        for ind := 0 to ListaTransf.Count - 1 do
        begin
           objAux := TObjAux(ListaTransf.Objects[ind]);
           with objAux do
           begin
             if (Adiant <> 0) and (not (dtData1.date + 5 < UltimodiaMes(dtData1.date))) then continue;  // isola o
             if (copy(ListaTRansf.Strings[ind],3,2) = 'A1') or
                (copy(ListaTRansf.Strings[ind],3,2) = 'A4') or
                (copy(ListaTRansf.Strings[ind],3,2) = 'A5')  then
             begin
                tdatapadrao :=  dtaCredito;
                break;
             end;
           end;
        end;
      end;
      with tblMov_pgrc do
      begin
         setkey;
         FieldbyName('DOC').asstring := '';
         FieldbyName('DATA').asDateTime := tdatapadrao;
         gotonearest;
         while (FieldbyName('DATA').asDateTime = tdataPadrao) and (not eof) do
         begin
            if (FieldbyName('DOC_FISC').asstring <> 'SIST_RURAL') then
            begin
               next;
               continue;
            end;
            tmov_id :=  fieldbyName('MOV_ID').asInteger;
            with tblMov_Fin do
            begin
               setkey;
               FieldbyName('OUTRO_ID').asInteger := tmov_id;
               gotonearest;
               while (FieldbyName('OUTRO_ID').asInteger = tmov_id) and (not eof)  do
               begin
                  if (not fieldbyName('CREDITO').isnull) and
                   ( (copy(fieldbyName('CREDITO').asString,1,2) <> '00')) then
                  begin
                    edit;
                    FieldbyName('OUTRO_ID').asInteger := 0;
                    post;
                    next;
                    continue;
                  end;
                  delete;
               end;
            end;
            with tblCentro do
            begin
               setkey;
               FieldbyName('MOV_ID').asInteger := tmov_id;
               gotonearest;
               while (FieldbyName('MOV_ID').asInteger = tmov_id) and (not eof) do
               begin
                  delete;
               end;
            end;
            delete;
         end;
      end;

    end;
  except
    showMessage('Erro Deletar');
    Screen.Cursor := velhoCursor;
    exit;

  end;





  try
  with DmTRab do
  begin
      with tblMov_Fin do
      begin
        indexname := 'IFIN1';
        indexdefs.update;
      end;

      for ind := 0 to ListaTransf.Count - 1 do
      begin
         objAux := TObjAux(ListaTransf.Objects[ind]);
         with objAux do
         begin
             if valor = 0 then continue;
             if copy(ListaTRansf.Strings[ind],3,2) = 'A1' then
             begin  // folhas de pag. clt
                tblMov_pgrc.Insert;
                tblMov_pgrc.FieldByName('DATA').value :=  dtaCredito;
                tblMov_pgrc.FieldByName('DATA_EMI').value := dtaCredito;
                tblMov_pgrc.FieldByName('VALOR').value :=  VALOR;
                tblMov_pgrc.FieldByName('CREDITO').asString := Credito;
                tblMov_pgrc.FieldByName('HIST').asString := 'PROV.PAG FOLHAS';
                tblMov_pgrc.FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                tblMov_pgrc.Post;


                with tblMov_Fin do
                begin
                  with QrAdiant do
                  begin
                     ParambyName('PData1').AsDateTime := oAtualFolha.inicio;
                     ParambyName('PData2').AsDateTime := ultimodiames(dtData1.date);
                     ParambyName('PSETOR').AsString := Setor;
                     active := true;
                  end;
                      // tdataPadrao := ;
                  tadiant := 0;
                  if not QrAdiant.eof then
                  begin
                    if (not QrAdiant.FieldbyName('DATA').isnull) and
                     not( QrAdiant.FieldbyName('tadiant').isnull)  then
                    begin
                       tdataPadrao :=  QrAdiant.FieldbyName('DATA').Value;
                       tadiant :=   QrAdiant.FieldbyName('tAdiant').Value;
                    end;
                  end;
                  QrAdiant.active := false;
                  totadiant := 0;
                  if tadiant <> 0 then
                  begin
                    setkey;
                    FieldbyName('DOC').asstring := '';
                    FieldbyName('DATA').asDateTime := tdatapadrao;
                    gotonearest;
                    tsetor := trim(Setor);
                    if length(tsetor) = 1 then
                        tsetor := '0'+tsetor;
                    while    (FieldbyName('DATA').asDateTime < (tdataPadrao + 3) ) and
                          (totadiant < tadiant) and  (not eof) do
                    begin
                       if (FieldbyName('DOC_FISC').asstring <> 'SIST_RURAL') then
                       begin
                          next;
                          continue;
                       end;

                       if   ((pos('['+SETOR+']',FieldbyName('HIST').asString ) <> 0) or
                             (pos('['+tsetor+']',FieldbyName('HIST').asString ) <> 0))
                          and
                              (FieldByName('DEBITO').asString = Credito)    then
                       begin
                             edit;
                             fieldbyName('OUTRO_ID').asInteger := tblMov_pgrc.fieldbyName('MOV_ID').asInteger;
                             totadiant := totadiant + FieldbyName('VALOR').asFloat;
                             post;
                             break;
                       end;
                       next;
                    end;
                  end;
                  Insert;
                  FieldByName('DATA').value :=  dtaDebito;
                  FieldByName('DATA_EMI').value :=  dtaDebito;
                  if totadiant > VALOR then
                     FieldByName('VALOR').value :=  0
                  else
                     FieldByName('VALOR').value :=  (VALOR - totadiant);


                  FieldByName('FORN').asString := Descricao;
                  FieldByName('HIST').asString := 'PG FOLHA CLT '+Descricao;
                  FieldbyName('DOC_FISC').asString := 'SIST_RURAL';

                  Post;
                end;
                for ind1 := 0 to IndList.Count - 1 do
                begin
                  oServ := TRegServico(ListaServico.Objects[integer(IndList[ind1])]);
                  if (oServ.SALARIO - oServ.INSS + oServ.SALFAM) = 0 then continue;
                  with tblCentro do
                  begin
                     Insert;
                     FieldByName('DATA').value := dtaDebito;
                     FieldByName('NUM_MOD').value :=  oserv.NUMMOD;
                     FieldByName('CODSER').value :=   oServ.CODSER;
                     FieldByName('SETOR').value := oServ.SETOR;
                     FieldByName('GLEBA').value := oServ.CENTRO;
                     FieldByName('QUADRA').value := oServ.QUADRA;
                     FieldByName('VALOR').value :=  oServ.SALARIO - oServ.INSS + oServ.SALFAM;
                     FieldByName('ICODSER').asInteger := 4;
                     FieldByName('HISTORICO').asString := 'PG FOLHA RURAL CLT';
                     FieldByName('DOC').asString := 'SIST_RURAL';

                     Post;
                   end;
                end;
             end;
             if copy(ListaTRansf.Strings[ind],3,2) = 'A4' then
             begin
                tblMov_pgrc.Insert;
                tblMov_pgrc.FieldByName('DATA').value :=  dtaCredito;
                tblMov_pgrc.FieldByName('DATA_EMI').value := dtaCredito;
                tblMov_pgrc.FieldByName('VALOR').value :=  VALOR;
                tblMov_pgrc.FieldByName('CREDITO').asString := Credito;
                tblMov_pgrc.FieldByName('HIST').asString := 'PROV.PAG FOLHA TAREFEIROS';
                tblMov_pgrc.FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                tblMov_pgrc.Post;


                with tblMov_Fin do
                begin
                  Insert;
                  FieldByName('DATA').value :=  dtaDebito;
                  FieldByName('DATA_EMI').value :=  dtaDebito;
                  FieldByName('VALOR').value :=  VALOR;
                  FieldByName('FORN').asString := Descricao;
                  FieldByName('HIST').asString := 'PG FOLHA TAREFEIRO '+Descricao;
                  FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                  Post;
                end;
                for ind1 := 0 to IndList.Count - 1 do
                begin
                  oServ := TRegServico(ListaServico.Objects[integer(IndList[ind1])]);
                  if (oServ.SALARIO = 0) then continue;
                  with tblCentro do
                  begin
                     Insert;
                     FieldByName('DATA').value := dtaDebito;
                     FieldByName('NUM_MOD').value :=  oserv.NUMMOD;
                     FieldByName('CODSER').value :=   oServ.CODSER;
                     FieldByName('SETOR').value := oServ.SETOR;
                     FieldByName('GLEBA').value := oServ.CENTRO;
                     FieldByName('QUADRA').value := oServ.QUADRA;
                     FieldByName('VALOR').value :=  oServ.SALARIO;
                     FieldByName('ICODSER').asInteger := 4;
                     FieldByName('HISTORICO').asString := 'PG FOLHA RURAL TAREFEIRO';
                     FieldByName('DOC').asString := 'SIST_RURAL';
                     Post;
                   end;
                end;
             end;
             if copy(ListaTRansf.Strings[ind],3,2) = 'A5' then
             begin  // folhas Avulsos
                tblMov_pgrc.Insert;
                tblMov_pgrc.FieldByName('DATA').value :=  dtaCredito;
                tblMov_pgrc.FieldByName('DATA_EMI').value := dtaCredito;
                tblMov_pgrc.FieldByName('VALOR').value :=  VALOR;
                tblMov_pgrc.FieldByName('CREDITO').asString := Credito;
                tblMov_pgrc.FieldByName('HIST').asString := 'PROV.PAG FOLHA AVULSOS';
                tblMov_pgrc.FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                tblMov_pgrc.Post;


                with tblMov_Fin do
                begin
                  Insert;
                  FieldByName('DATA').value :=  dtaDebito;
                  FieldByName('DATA_EMI').value :=  dtaDebito;
                  FieldByName('VALOR').value :=  VALOR;
                  FieldByName('FORN').asString := Descricao;
                  FieldByName('HIST').asString := 'PG FOLHA AVULSO '+Descricao;
                  FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                  Post;
                end;
                for ind1 := 0 to IndList.Count - 1 do
                begin
                  oServ := TRegServico(ListaServico.Objects[integer(IndList[ind1])]);
                  if (oServ.SALARIO = 0) then continue;
                  with tblCentro do
                  begin
                     Insert;
                     FieldByName('DATA').value := dtaDebito;
                     FieldByName('NUM_MOD').value :=  oserv.NUMMOD;
                     FieldByName('CODSER').value :=   oServ.CODSER;
                     FieldByName('SETOR').value := oServ.SETOR;
                     FieldByName('GLEBA').value := oServ.CENTRO;
                     FieldByName('QUADRA').value := oServ.QUADRA;
                     FieldByName('VALOR').value :=  oServ.SALARIO;
                     FieldByName('ICODSER').asInteger := 4;
                     FieldByName('HISTORICO').asString := 'PG FOLHA RURAL AVULSOS';
                     FieldByName('DOC').asString := 'SIST_RURAL';
                     Post;
                   end;
                end;
             end;
             if copy(ListaTRansf.Strings[ind],3,2) = 'A2' then
             begin  //
                tblMov_pgrc.Insert;
                tblMov_pgrc.FieldByName('DATA').value :=  dtaCredito;
                tblMov_pgrc.FieldByName('DATA_EMI').value := dtaCredito;
                tblMov_pgrc.FieldByName('VALOR').value :=  VALOR;
                tblMov_pgrc.FieldByName('CREDITO').asString := Credito;
                tblMov_pgrc.FieldByName('HIST').asString := 'PROV.PAG INSS FOLHA';
                tblMov_pgrc.FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                tblMov_pgrc.Post;


                with tblMov_Fin do
                begin
                  Insert;
                  FieldByName('DATA').value :=  dtaDebito;
                  FieldByName('DATA_EMI').value :=  dtaDebito;
                  FieldByName('VALOR').value :=  VALOR;
                  FieldByName('FORN').asString := 'INSS - INSTITUTO NACIONAL DO SEGURO SOCIAL';
                  FieldByName('HIST').asString := 'PAG INSS SOBRE A FOLHA';
                  FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                  Post;
                end;
                for ind1 := 0 to IndList.Count - 1 do
                begin
                  oServ := TRegServico(ListaServico.Objects[integer(IndList[ind1])]);
                  if (oServ.INSS - oServ.SALFAM + oServ.TERC) = 0  then continue;
                  with tblCentro do
                  begin
                     Insert;
                     FieldByName('DATA').value := dtaDebito;
                     FieldByName('NUM_MOD').value :=  oserv.NUMMOD;
                     FieldByName('CODSER').value :=   oServ.CODSER;
                     FieldByName('SETOR').value := oServ.SETOR;
                     FieldByName('GLEBA').value := oServ.CENTRO;
                     FieldByName('QUADRA').value := oServ.QUADRA;
                     FieldByName('VALOR').value :=  oServ.INSS - oServ.SALFAM + oServ.TERC;
                     FieldByName('ICODSER').asInteger := 5;
                     FieldByName('HISTORICO').asString := 'ENCARGOS PAGOS INSS SOBRE FOLHA e FERIAS';
                     FieldByName('DOC').asString := 'SIST_RURAL';
                     Post;
                   end;
                end;
             end;
             if copy(ListaTRansf.Strings[ind],3,2) = 'A3' then
             begin  //
                tblMov_pgrc.Insert;
                tblMov_pgrc.FieldByName('DATA').value :=  dtaCredito;
                tblMov_pgrc.FieldByName('DATA_EMI').value := dtaCredito;
                tblMov_pgrc.FieldByName('VALOR').value :=  VALOR;
                tblMov_pgrc.FieldByName('CREDITO').asString := Credito;
                tblMov_pgrc.FieldByName('HIST').asString := 'PROV.PAG FGTS FOLHA';
                tblMov_pgrc.FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                tblMov_pgrc.Post;
                with tblMov_Fin do
                begin
                  Insert;
                  FieldByName('DATA').value :=  dtaDebito;
                  FieldByName('DATA_EMI').value :=  dtaDebito;
                  FieldByName('VALOR').value :=  VALOR;
                  FieldByName('FORN').asString := 'CAIXA ECONOMICA FEDERAL ';
                  FieldByName('HIST').asString := 'PAG FGTS FOLHA';
                  FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                  Post;
                end;
                for ind1 := 0 to IndList.Count - 1 do
                begin
                  oServ := TRegServico(ListaServico.Objects[integer(IndList[ind1])]);
                  if oServ.FGTS = 0 then continue;
                  with tblCentro do
                  begin
                     Insert;
                     FieldByName('DATA').value := dtaDebito;
                     FieldByName('NUM_MOD').value :=  oserv.NUMMOD;
                     FieldByName('CODSER').value :=   oServ.CODSER;
                     FieldByName('SETOR').value := oServ.SETOR;
                     FieldByName('GLEBA').value := oServ.CENTRO;
                     FieldByName('QUADRA').value := oServ.QUADRA;
                     FieldByName('VALOR').value :=  oServ.FGTS;
                     FieldByName('ICODSER').asInteger := 5;
                     FieldByName('HISTORICO').asString := 'FGTS PAGOS SOBRE FOLHA';
                     FieldByName('DOC').asString := 'SIST_RURAL';
                     Post;
                   end;
                end;
             end;
             if copy(ListaTRansf.Strings[ind],3,2) = 'A6' then
             begin  //
                tblMov_pgrc.Insert;
                tblMov_pgrc.FieldByName('DATA').value :=  dtaCredito;
                tblMov_pgrc.FieldByName('DATA_EMI').value := dtaCredito;
                tblMov_pgrc.FieldByName('VALOR').value :=  VALOR;
                tblMov_pgrc.FieldByName('CREDITO').asString := Credito;
                tblMov_pgrc.FieldByName('HIST').asString := 'PROV.PAG FGTS FERIAS';
                tblMov_pgrc.FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                tblMov_pgrc.Post;

                with tblMov_Fin do
                begin
                  Insert;
                  FieldByName('DATA').value :=  dtaDebito;
                  FieldByName('DATA_EMI').value :=  dtaDebito;
                  FieldByName('VALOR').value :=  VALOR;
                  FieldByName('FORN').asString := 'CAIXA ECONOMICA FEDERAL ';
                  FieldByName('HIST').asString := 'PAG FGTS FOLHA';
                  FieldbyName('DOC_FISC').asString := 'SIST_RURAL';

                  Post;
                end;
                for ind1 := 0 to IndList.Count - 1 do
                begin
                  oServ := TRegServico(ListaServico.Objects[integer(IndList[ind1])]);
                  if oServ.FGTS = 0 then continue;
                  with tblCentro do
                  begin
                     Insert;
                     FieldByName('DATA').value := dtaDebito;
                     FieldByName('NUM_MOD').value :=  oserv.NUMMOD;
                     FieldByName('CODSER').value :=   oServ.CODSER;
                     FieldByName('SETOR').value := oServ.SETOR;
                     FieldByName('GLEBA').value := oServ.CENTRO;
                     FieldByName('QUADRA').value := oServ.QUADRA;
                     FieldByName('VALOR').value :=  oServ.FGTS;
                     FieldByName('ICODSER').asInteger := 5;
                     FieldByName('HISTORICO').asString := 'FGTS PAGOS SOBRE FERIAS';
                     FieldByName('DOC').asString := 'SIST_RURAL';
                     Post;
                   end;
                end;
             end;
         end;
         objAux.IndList.Free;
         objAux.Free;
      end;

  end;
  finally
    with dmtrab do begin
      tblMov_pgrc.Active := false;
      tblMov_Fin.Active := false;
      tblCentro.Active := false;
      tblCentro.BeforePost := OldBeforeCentro;
      tblMov_PgRc.BeforePost := OldBeforePGRC;
      tblMov_Fin.BeforePost := OldBeforeFin;
    end;

    ReindexDBF(tblCentro);
    ReindexDBF(dmTRab.tblMov_fin);
    ReindexDBF(dmTRab.tblMov_Pgrc);

    //CrieIndexDBTrabalho(tblCentro);
    sbTRansfere.Enabled := false;
    Screen.Cursor := velhoCursor;
  end;








end;




function TFrmRelCLT.sbTransfereDemi:Boolean;
// fazer as transferencias
{
Function Deleta_MovFin(tblMov_Fin : TTable; tmov_id : integer;ttrab,descricao:string;pergunte:boolean):integer;

begin

result := -1;
with tblMov_Fin do
begin
   setkey;
   FieldbyName('OUTRO_ID').asInteger := tmov_id;
   if ttrab <> '9999' then
   begin
      if not (gotokey and ( (Fieldbyname('FORN').asString = Descricao) or
        ( (Fieldbyname('DEBITO').asString = 'IMP # FGTS') and
         (pos(trim(copy(Descricao,1,20)),FieldbyName('HIST').asString) <> 0)  ) )) then
       exit;

       if Pergunte and (MessageDlg('Altera/Deleta '+Descricao +'?',mtConfirmation,[mbYes,mbNo],0) = mrNo) then
       begin
          result := 0;  //noaltera := true;
         exit;
       end
       else
         result := 1;

   end
   else
   begin
       if (gotokey and ( (Fieldbyname('DEBITO').asString = 'IMP # INSS') or
          (Fieldbyname('DEBITO').asString = 'IMP # FGTS')) )  then      result := 1
       else       exit;
   end;

   setkey;
   FieldbyName('OUTRO_ID').asInteger := tmov_id;
   gotonearest;
   while (FieldbyName('OUTRO_ID').asInteger = tmov_id) and (not eof)  do
   begin
      if (not fieldbyName('CREDITO').isnull) and
         ( (copy(fieldbyName('CREDITO').asString,1,2) <> '00') ) then
      begin
          if Pergunte and (MessageDlg(fieldbyName('CREDITO').asString +' - '+Descricao +' já lançado no Financeiro. Exclui?',mtConfirmation,[mbYes,mbNo],0) = mrNo) then
          begin
             result := 0;
             exit;
           //noaltera := true;
           //continue;
          end;
      end;
      next;
   end;
   setkey;
   FieldbyName('OUTRO_ID').asInteger := tmov_id;
   gotonearest;
   while (FieldbyName('OUTRO_ID').asInteger = tmov_id) and (not eof)  do
   begin
      delete;
   end;
end;

with tblCentro do
begin
  setkey;
  FieldbyName('MOV_ID').asInteger := tmov_id;
  gotonearest;
  while (FieldbyName('MOV_ID').asInteger = tmov_id) and (not eof) do
  begin
     delete;
  end;
end;


end;


var
tativo, tativo_DetalheCentro, tativo_Detalhe1 , tret: boolean;
ttipo : integer;
i,ind,ind1,j, ind2 : integer;
velhoCursor : TCursor;
objAux : TObjAux;
oServ : TRegServico;
tdatapadrao : TDateTime;
TMOV_ID, z : INTEGER;
oldBeforePGRC,oldBeforeFIN,oldBeforeCentro : TDataSetNotifyEvent;
totadiant, tadiant : double;
tsetor, ttrab : string;
mselecao : TGridRect;
pergunte : boolean;
begin



 result := false;
 if ListaServico.Count < 1 then    exit;
 if ListaTRansf.Count < 1 then    exit;
 If ExisteForm(TFrmFiltropgrc,FrmFiltropgrc) then
 begin
   ShowMessage('Feche Primeiro o Filtro PAGAMENTO');
   exit;
 end;
 If ExisteForm(TFrmfILTROfINAN,FrmFiltroFinan) then
 begin
   ShowMessage('Feche Primeiro o Filtro Financeiro');
   exit;
 end;
 dmtrab.tblCLTFOLHA.active := false;
 dmtrab.tblCLTCAD.active := false;




  Screen.Cursor := CRHourGlass;

  with dmFinan do
  begin
    dsPagar.DataSet.active := false;
    dsMestre.DataSet.active := false;
    dsCentros.DataSet.active := false;
    if OMestre.Otable.Active = true then   OMestre.Otable.Active := false;
    if ODEtalhe1.Otable.Active = true then ODEtalhe1.Otable.Active := false;
    if ODEtalheCentro.Otable.Active = true then ODEtalheCentro.Otable.Active := false;
    dmtrab.tblCtaCentro.active := false;
  end;





 /// Transferencia dos Demitidos
with QrAdiantDemitidos do
begin
     Params.Clear;
     Params.CreateParam(ftDate,'PDATA1',ptunKnown);
     Params.CreateParam(ftDate,'PDATA2',ptunKnown);
     Params.CreateParam(ftString,'PTRAB',ptunKnown);
     with SQL do
     begin
         Clear;
         Add('Select TRAB, DATA, SUM(ADIANT) as tAdiant ');
         Add('   FROM CLTADIAN');
         Add(' where ');
         Add(' ( DATA BETWEEN :PDATA1 and :PDATA2)');
         Add(' and ( TRAB =  :PTRAB) group by Trab,Data');
     end;
     prepare;
end;




Screen.Cursor := CRHourGlass;

with dmFinan do
begin
    dsPagar.DataSet.active := false;
    dsMestre.DataSet.active := false;
    dsCentros.DataSet.active := false;
    if OMestre.Otable.Active = true then   OMestre.Otable.Active := false;
    if ODEtalhe1.Otable.Active = true then ODEtalhe1.Otable.Active := false;
    if ODEtalheCentro.Otable.Active = true then ODEtalheCentro.Otable.Active := false;
    dmtrab.tblCtaCentro.active := false;
 end;




try
 with dmTRab do
 begin
    with TblMov_PgRc do
    begin
      oldBeforePGRC := BeforePost;
      BeforePost := tblMovFinBeforePost;
      active := true;
      indexname := 'IPGRC1';
      indexdefs.update;
    end;

    with tblMov_Fin do
    begin
      oldBeforeFIN := BeforePost;
      BeforePost := tblMovFinBeforePost;
      active := true;
      indexname := 'IFIN6';
      indexdefs.update;
    end;

    with tblCentro do
    begin
      oldBeforeCentro := BeforePost;
      BeforePost := tblCtaCentroBeforePost;
      active := true;
      indexname := 'ICTAC4';
      indexdefs.update;
    end;


    ttrab := '';
    for ind := 0 to ListaTransf.Count - 1 do
    begin
       if copy(ListaTransf.Strings[ind],1,2) <> '99' then
       begin
          tret := true;
          if oPesquisa.Pagina['Geral'] <> nil then
          with oPesquisa.Pagina['Geral']   do
          for z := 0 to NumLinhas - 1 do
          if checked[z] and (variavel[z,0] <> '') then
          begin
              if z = 2 then
                 tret := PesquisaIgualdade(variavel[z,0],copy(ListaTransf.Strings[ind],3,4));
              if z = 0 then
                    tret := PesquisaIgualdade(variavel[z,0],copy(ListaTransf.Strings[ind],1,2));
               if tret = false then break;
          end;
          if tret = false then  continue;
       end;

       if (ttrab <> '') and  (ttrab = copy(ListaTRansf.Strings[ind],3,4)) then  continue;

       ttrab := copy(ListaTRansf.Strings[ind],3,4);
       objAux := TObjAux(ListaTransf.Objects[ind]);

       with objAux do
       begin
         tdatapadrao :=  demi;
         with tblMov_pgrc do
         begin
            setkey;
            FieldbyName('DOC').asstring := '';
            FieldbyName('DATA').asDateTime := dtaCredito;
            gotonearest;
            noaltera := false;
            pergunte := true;
            while (FieldbyName('DATA').asDateTime = demi) and (not eof) and (not noaltera) do
            begin
               if (FieldbyName('DOC_FISC').asstring <> 'SIST_RESC') then
               begin
                 next;
                 continue;
               end;
               tmov_id := Deleta_MovFin(tblMov_Fin, fieldbyName('MOV_ID').asInteger,ttrab,descricao,pergunte);
               if tmov_id = -1 then
               begin
                  next;
                  continue;
               end;
               if tmov_id = 0 then
               begin
                  noaltera := true;
                  break;
               end;
               delete;
               pergunte := false;

            end;
         end;
         if noaltera then
         begin
            for ind2 := ind to  ListaTRansf.Count - 1 do
            begin
               if ListaTransf.Strings[ind2] = ttrab then
                   TObjAux(ListaTransf.Objects[ind2]).noaltera := true;
            end;
         end;

       end;

    end;
 end;
except
   showMessage('Erro Deletar');
   Screen.Cursor := velhoCursor;
   exit;

end;





try
  with DmTRab do
  begin

    with tblMov_Fin do
    begin
      indexname := 'IFIN1';
      indexdefs.update;
    end;
    for ind := 0 to ListaTransf.Count - 1 do
    begin
       objAux := TObjAux(ListaTransf.Objects[ind]);
       with objAux do
       begin
             if valor = 0 then continue;
             if copy(ListaTransf.Strings[ind],1,2) <> '99' then
             begin
              tret := true;
              if oPesquisa.Pagina['Geral'] <> nil then
              with oPesquisa.Pagina['Geral']   do
                for z := 0 to NumLinhas - 1 do
               if checked[z] and (variavel[z,0] <> '') then
               begin
                  if z = 2 then
                     tret := PesquisaIgualdade(variavel[z,0],copy(ListaTransf.Strings[ind],3,4));
                  if z = 0 then
                     tret := PesquisaIgualdade(variavel[z,0],copy(ListaTransf.Strings[ind],1,2));
                  if tret = false then break;
               end;
              if tret = false then  continue;
             end;

             if copy(ListaTRansf.Strings[ind],7,3) = 'A01' then
             begin  // folhas de pag. clt

                tblMov_pgrc.Insert;
                tblMov_pgrc.FieldByName('DATA').value :=  dtaCredito;
                tblMov_pgrc.FieldByName('DATA_EMI').value := dtaCredito;
                tblMov_pgrc.FieldByName('VALOR').value :=  VALOR;
                tblMov_pgrc.FieldByName('CREDITO').asString := Credito;
                tblMov_pgrc.FieldByName('HIST').asString := TipoLancamento;
                tblMov_pgrc.FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                tblMov_pgrc.Post;

                totAdiant := PesqAdiantDemitido(tblMov_Fin,tblMov_pgrc,objAux);
                with tblMov_Fin do
                begin
                  Insert;
                  FieldByName('DATA').value :=  dtaDebito;
                  FieldByName('DATA_EMI').value :=  dtaDebito;
                  if totadiant > VALOR then
                     FieldByName('VALOR').value :=  0
                  else
                     FieldByName('VALOR').value :=  (VALOR - totadiant);

                  FieldByName('FORN').asString := Descricao;
                  FieldByName('HIST').asString := TipoLancamento;
                  FieldbyName('DOC_FISC').asString := 'SIST_RESC';

                  Post;
                end;
                for ind1 := 0 to IndList.Count - 1 do
                begin
                  oServ := TRegServico(ListaServico.Objects[integer(IndList[ind1])]);
                  if (oServ.SALARIO - oServ.INSS + oServ.SALFAM) = 0 then continue;
                  with tblCentro do
                  begin
                     Insert;
                     FieldByName('DATA').value := dtaDebito;
                     FieldByName('NUM_MOD').value :=  oserv.NUMMOD;
                     FieldByName('CODSER').value :=   oServ.CODSER;
                     FieldByName('SETOR').value := oServ.SETOR;
                     FieldByName('GLEBA').value := oServ.CENTRO;
                     FieldByName('QUADRA').value := oServ.QUADRA;
                     FieldByName('VALOR').value :=  oServ.SALARIO - oServ.INSS + oServ.SALFAM;
                     FieldByName('ICODSER').asInteger := 4;
                     FieldByName('HISTORICO').asString := TipoLAncamento + DESCRICAO;
                     FieldByName('DOC').asString := 'SIST_RESC';

                     Post;
                   end;
                end;
             end;

               // PAGO DECIMO RESCISÃO
             if copy(ListaTRansf.Strings[ind],7,3) = 'A02' then
             begin
                tblMov_pgrc.Insert;
                tblMov_pgrc.FieldByName('DATA').value :=  dtaCredito;
                tblMov_pgrc.FieldByName('DATA_EMI').value := dtaCredito;
                tblMov_pgrc.FieldByName('VALOR').value :=  VALOR;
                tblMov_pgrc.FieldByName('CREDITO').asString := Credito;
                tblMov_pgrc.FieldByName('HIST').asString := TipoLancamento;
                tblMov_pgrc.FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                tblMov_pgrc.Post;

                with tblMov_Fin do
                begin
                  Insert;
                  FieldByName('DATA').value :=  dtaDebito;
                  FieldByName('DATA_EMI').value :=  dtaDebito;
                  FieldByName('VALOR').value :=  VALOR;
                  FieldByName('FORN').asString := Descricao;
                  FieldByName('HIST').asString := TipoLAncamento;
                  FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                  Post;
                end;
                for ind1 := 0 to IndList.Count - 1 do
                begin

                 oServ := TRegServico(ListaServico.Objects[integer(IndList[ind1])]);
                 if (oServ.SALARIO = 0) then continue;
                  with tblCentro do
                  begin
                     Insert;
                     FieldByName('DATA').value := dtaDebito;
                     FieldByName('NUM_MOD').value :=  oserv.NUMMOD;
                     FieldByName('CODSER').value :=   oServ.CODSER;
                     FieldByName('SETOR').value := oServ.SETOR;
                     FieldByName('GLEBA').value := oServ.CENTRO;
                     FieldByName('QUADRA').value := oServ.QUADRA;
                     FieldByName('VALOR').value :=  oServ.SALARIO - oServ.INSS;
                     FieldByName('ICODSER').asInteger := 5;
                     FieldByName('HISTORICO').asString := TipoLAncamento+DESCRICAO;
                     FieldByName('DOC').asString := 'SIST_RESC';
                     Post;
                   end;
                end;
             end;

             //'INSS S/ SDO SALARIO RESCISÕES (GERAL no FINAL IGUAL DAS FOLHAS);
             if copy(ListaTRansf.Strings[ind],7,3) = 'A06' then
             begin  //
                tblMov_pgrc.Insert;
                tblMov_pgrc.FieldByName('DATA').value :=  dtaCredito;
                tblMov_pgrc.FieldByName('DATA_EMI').value := dtaCredito;
                tblMov_pgrc.FieldByName('VALOR').value :=  VALOR;
                tblMov_pgrc.FieldByName('CREDITO').asString := Credito;
                tblMov_pgrc.FieldByName('HIST').asString := tipoLancamento;
                tblMov_pgrc.FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                tblMov_pgrc.Post;


                with tblMov_Fin do
                begin
                  Insert;
                  FieldByName('DATA').value :=  dtaDebito;
                  FieldByName('DATA_EMI').value :=  dtaDebito;
                  FieldByName('VALOR').value :=  VALOR;
                  FieldByName('FORN').asString := 'INSS - INSTITUTO NACIONAL DO SEGURO SOCIAL';
                  FieldByName('HIST').asString := 'PG INSS '+Descricao;
                  FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                  Post;
                end;
                for ind1 := 0 to IndList.Count - 1 do
                begin
                  oServ := TRegServico(ListaServico.Objects[integer(IndList[ind1])]);
                  if (oServ.SALARIO = 0) then continue;
                  with tblCentro do
                  begin
                     Insert;
                     FieldByName('DATA').value := dtaDebito;
                     FieldByName('NUM_MOD').value :=  oserv.NUMMOD;
                     FieldByName('CODSER').value :=   oServ.CODSER;
                     FieldByName('SETOR').value := oServ.SETOR;
                     FieldByName('GLEBA').value := oServ.CENTRO;
                     FieldByName('QUADRA').value := oServ.QUADRA;
                     FieldByName('VALOR').value :=  (oServ.INSS - oServ.SALFAM + oServ.TErc);
                     FieldByName('ICODSER').asInteger := 5;
                     FieldByName('HISTORICO').asString := TipoLancamento+Descricao;
                     FieldByName('DOC').asString := 'SIST_RESC';
                     Post;
                   end;
                end;
             end;
            //FGTS VALORES GERAIS (FGTS S/ SDO SALARIO e DECIMO RESCISÕES) e sobre aviso indenizado
            // para os demitidos (J e H) (iniciativa do empregado ou justa causa )
             if (copy(ListaTRansf.Strings[ind],1,6) = '999999') and
             ((copy(ListaTRansf.Strings[ind],7,3) = 'A07') or (copy(ListaTRansf.Strings[ind],7,3) = 'A11')) then
             begin  //
                 tblMov_pgrc.Insert;
                 tblMov_pgrc.FieldByName('FORN').asString := 'CAIXA ECONOMICA FEDERAL ';
                 tblMov_pgrc.FieldByName('DATA').value :=  dtaCredito;
                 tblMov_pgrc.FieldByName('DATA_EMI').value := dtaCredito;
                 tblMov_pgrc.FieldByName('VALOR').value :=  VALOR;
                 tblMov_pgrc.FieldByName('CREDITO').asString := Credito;
                 tblMov_pgrc.FieldByName('HIST').asString := TipoLancamento;
                 tblMov_pgrc.FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                 tblMov_pgrc.Post;
                 with tblMov_Fin do
                 begin
                    Insert;
                    FieldByName('DATA').value :=  dtaDebito;
                    FieldByName('DATA_EMI').value :=  dtaDebito;
                    FieldByName('VALOR').value :=  VALOR;
                    FieldByName('FORN').asString := 'CAIXA ECONOMICA FEDERAL ';
                    FieldByName('HIST').asString := 'PG FGTS '+Descricao;
                    FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                    Post;
                 end;
                 for ind2 := 0 to IndList.Count - 1 do
                 begin
                    oServ := TRegServico(ListaServico.Objects[integer(IndList[ind2])]);
                    if (oServ.SALARIO = 0) then continue;
                    with tblCentro do
                    begin
                      Insert;
                     FieldByName('DATA').value := dtaDebito;
                     FieldByName('NUM_MOD').value :=  oserv.NUMMOD;
                     FieldByName('CODSER').value :=   oServ.CODSER;
                     FieldByName('SETOR').value := oServ.SETOR;
                     FieldByName('GLEBA').value := oServ.CENTRO;
                     FieldByName('QUADRA').value := oServ.QUADRA;
                     FieldByName('VALOR').value :=  oServ.FGts;
                     FieldByName('ICODSER').asInteger := 5;
                     FieldByName('HISTORICO').asString := tipoLancamento;
                     FieldByName('DOC').asString := 'SIST_RESC';
                     Post;
                    end;
                 end;
             end;


       end;
    end;
    totAdiant := 0; // guardar o total dos diversos tipos de ferias p/ lancamento único
    ttrab := '';
    for ind := 0 to ListaTransf.Count - 1 do
    begin
       if not((copy(ListaTRansf.Strings[ind],7,3) = 'A03') or
                (copy(ListaTRansf.Strings[ind],7,3) = 'A04') or
                (copy(ListaTRansf.Strings[ind],7,3) = 'A05'))    then
          continue;
       if copy(ListaTransf.Strings[ind],1,2) <> '99' then
       begin
          tret := true;
          if oPesquisa.Pagina['Geral'] <> nil then
          with oPesquisa.Pagina['Geral']   do
            for z := 0 to NumLinhas - 1 do
               if checked[z] and (variavel[z,0] <> '') then
               begin
                  if z = 2 then
                     tret := PesquisaIgualdade(variavel[z,0],copy(ListaTransf.Strings[ind],3,4));
                  if z = 0 then
                     tret := PesquisaIgualdade(variavel[z,0],copy(ListaTransf.Strings[ind],1,2));
                  if tret = false then break;
             end;
          if tret = false then  continue;
       end;
       if (ttrab <> '') and  (ttrab = copy(ListaTRansf.Strings[ind],3,4)) then
          continue;
       ttrab := copy(ListaTRansf.Strings[ind],3,4);
       totadiant := 0;
       ind1 := 0;
       while ind1 < ListaTransf.Count - 1 do
       begin
          if (ttrab = copy(ListaTRansf.Strings[ind1],3,4)) and
           ( (copy(ListaTRansf.Strings[ind1],7,3) = 'A03') or
                (copy(ListaTRansf.Strings[ind1],7,3) = 'A04') or
                (copy(ListaTRansf.Strings[ind1],7,3) = 'A05') )    then
          begin
             objAux := TObjAux(ListaTransf.Objects[ind1]);
             with objAux do
             begin
                if valor = 0 then continue;
                TotAdiant  := TotAdiant + VALOR;
             end;
          end;
          INC(ind1,1);
       end;
       if totadiant = 0 then continue;
       ind1 := 0;
       while ind1 < ListaTransf.Count - 1 do
       begin
          if (ttrab = copy(ListaTRansf.Strings[ind1],3,4)) and
           ( (copy(ListaTRansf.Strings[ind1],7,3) = 'A03') or
                (copy(ListaTRansf.Strings[ind1],7,3) = 'A04') or
                (copy(ListaTRansf.Strings[ind1],7,3) = 'A05'))    then
          begin
               objAux := TObjAux(ListaTransf.Objects[ind1]);
               with objAux do
               begin
                  if valor = 0 then continue;
                  if TotAdiant <> 0 then
                  begin
                     tblMov_pgrc.Insert;
                     tblMov_pgrc.FieldByName('DATA').value :=  dtaCredito;
                     tblMov_pgrc.FieldByName('DATA_EMI').value := dtaCredito;
                     tblMov_pgrc.FieldByName('VALOR').value :=  TotAdiant;
                     tblMov_pgrc.FieldByName('CREDITO').asString := Credito;
                     tblMov_pgrc.FieldByName('HIST').asString := TipoLancamento;
                     tblMov_pgrc.FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                     tblMov_pgrc.Post;
                    totadiant := 0;
                  end;
                  with tblMov_Fin do
                  begin
                    Insert;
                    FieldByName('DATA').value :=  dtaDebito;
                    FieldByName('DATA_EMI').value :=  dtaDebito;
                    FieldByName('VALOR').value :=  VALOR;
                    FieldByName('FORN').asString := Descricao;
                    FieldByName('HIST').asString := TipoLancamento;
                    FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                    Post;
                  end;
                  for ind2 := 0 to IndList.Count - 1 do
                  begin
                    oServ := TRegServico(ListaServico.Objects[integer(IndList[ind2])]);
                   if (oServ.SALARIO = 0) then continue;
                    with tblCentro do
                    begin
                      Insert;
                     FieldByName('DATA').value := dtaDebito;
                     FieldByName('NUM_MOD').value :=  oserv.NUMMOD;
                     FieldByName('CODSER').value :=   oServ.CODSER;
                     FieldByName('SETOR').value := oServ.SETOR;
                     FieldByName('GLEBA').value := oServ.CENTRO;
                     FieldByName('QUADRA').value := oServ.QUADRA;
                     FieldByName('VALOR').value :=  oServ.SALARIO;
                     FieldByName('ICODSER').asInteger := 5;
                     FieldByName('HISTORICO').asString := tipoLancamento+Descricao;
                     FieldByName('DOC').asString := 'SIST_RESC';
                     Post;
                    end;
                  end;
               end;
          end;
          INC(ind1,1);
       end;
    end;
    // inicio      // PAGO DECIMO INDENIZADO E AVISO INDENIZADO
    totAdiant := 0; //
    ttrab := '';
    for ind := 0 to ListaTransf.Count - 1 do
    begin
       if not((copy(ListaTRansf.Strings[ind],7,3) = 'A08') or
                (copy(ListaTRansf.Strings[ind],7,3) = 'A09'))    then
          continue;
       if copy(ListaTransf.Strings[ind],1,2) <> '99' then
       begin
          tret := true;
          if oPesquisa.Pagina['Geral'] <> nil then
          with oPesquisa.Pagina['Geral']   do
            for z := 0 to NumLinhas - 1 do
               if checked[z] and (variavel[z,0] <> '') then
               begin
                  if z = 2 then
                     tret := PesquisaIgualdade(variavel[z,0],copy(ListaTransf.Strings[ind],3,4));
                  if z = 0 then
                     tret := PesquisaIgualdade(variavel[z,0],copy(ListaTransf.Strings[ind],1,2));
                  if tret = false then break;
             end;
          if tret = false then  continue;
       end;

       if (ttrab <> '') and  (ttrab = copy(ListaTRansf.Strings[ind],3,4)) then
          continue;
       ttrab := copy(ListaTRansf.Strings[ind],3,4);
       totadiant := 0;
       ind1 := 0;
       while ind1 < ListaTransf.Count - 1 do
       begin
          if (ttrab = copy(ListaTRansf.Strings[ind1],3,4)) and
           ( (copy(ListaTRansf.Strings[ind1],7,3) = 'A09') or
                (copy(ListaTRansf.Strings[ind1],7,3) = 'A08') )    then
          begin
             objAux := TObjAux(ListaTransf.Objects[ind1]);
             with objAux do
             begin
                if valor = 0 then continue;
                TotAdiant  := TotAdiant + VALOR;
             end;
          end;
          INC(ind1,1);
       end;
       if totadiant = 0 then continue;
       ind1 := 0;
       while ind1 < ListaTransf.Count - 1 do
       begin
          if (ttrab = copy(ListaTRansf.Strings[ind1],3,4)) and
           ( (copy(ListaTRansf.Strings[ind1],7,3) = 'A09') or
                (copy(ListaTRansf.Strings[ind1],7,3) = 'A08'))    then
          begin
               objAux := TObjAux(ListaTransf.Objects[ind1]);
               with objAux do
               begin
                  if valor = 0 then continue;
                  if TotAdiant <> 0 then
                  begin
                     tblMov_pgrc.Insert;
                     tblMov_pgrc.FieldByName('DATA').value :=  dtaCredito;
                     tblMov_pgrc.FieldByName('DATA_EMI').value := dtaCredito;
                     tblMov_pgrc.FieldByName('VALOR').value :=  TotAdiant;
                     tblMov_pgrc.FieldByName('CREDITO').asString := Credito;
                     tblMov_pgrc.FieldByName('HIST').asString := TipoLancamento;
                     tblMov_pgrc.FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                     tblMov_pgrc.Post;
                    totadiant := 0;
                  end;
                  with tblMov_Fin do
                  begin
                    Insert;
                    FieldByName('DATA').value :=  dtaDebito;
                    FieldByName('DATA_EMI').value :=  dtaDebito;
                    FieldByName('VALOR').value :=  VALOR;
                    FieldByName('FORN').asString := Descricao;
                    FieldByName('HIST').asString := TipoLancamento;
                    FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                    Post;
                  end;
                  for ind2 := 0 to IndList.Count - 1 do
                  begin

                    oServ := TRegServico(ListaServico.Objects[integer(IndList[ind2])]);
                    if (oServ.SALARIO = 0) then continue;
                    with tblCentro do
                    begin
                      Insert;
                     FieldByName('DATA').value := dtaDebito;
                     FieldByName('NUM_MOD').value :=  oserv.NUMMOD;
                     FieldByName('CODSER').value :=   oServ.CODSER;
                     FieldByName('SETOR').value := oServ.SETOR;
                     FieldByName('GLEBA').value := oServ.CENTRO;
                     FieldByName('QUADRA').value := oServ.QUADRA;
                     FieldByName('VALOR').value :=  oServ.SALARIO;
                     FieldByName('ICODSER').asInteger := 5;
                     FieldByName('HISTORICO').asString := tipoLancamento+Descricao;
                     FieldByName('DOC').asString := 'SIST_RESC';
                     Post;
                    end;
                  end;
               end;
          end;
          INC(ind1,1);
       end;
    end;

    //fim do aviso + dec.aviso
    totAdiant := 0; // guardar o total dos diversos tipos de FGTS
    ttrab := '';
    for ind := 0 to ListaTransf.Count - 1 do
    begin
       if not((copy(ListaTRansf.Strings[ind],7,3) = 'A07') or
                (copy(ListaTRansf.Strings[ind],7,3) = 'A11') or
                (copy(ListaTRansf.Strings[ind],7,3) = 'A10'))    then
          continue;
       if copy(ListaTransf.Strings[ind],1,2) <> '99' then
       begin
          tret := true;
          if oPesquisa.Pagina['Geral'] <> nil then
          with oPesquisa.Pagina['Geral']   do
            for z := 0 to NumLinhas - 1 do
               if checked[z] and (variavel[z,0] <> '') then
               begin
                  if z = 2 then
                     tret := PesquisaIgualdade(variavel[z,0],copy(ListaTransf.Strings[ind],3,4));
                  if z = 0 then
                     tret := PesquisaIgualdade(variavel[z,0],copy(ListaTransf.Strings[ind],1,2));
                  if tret = false then break;
             end;
          if tret = false then  continue;
       end
       else continue;

       if (ttrab <> '') and  (ttrab = copy(ListaTRansf.Strings[ind],3,4)) then
          continue;
       ttrab := copy(ListaTRansf.Strings[ind],3,4);
       totadiant := 0;
       ind1 := 0;
       while ind1 < ListaTransf.Count - 1 do
       begin
          if (ttrab = copy(ListaTRansf.Strings[ind1],3,4)) and
           ( (copy(ListaTRansf.Strings[ind1],7,3) = 'A07') or
                (copy(ListaTRansf.Strings[ind1],7,3) = 'A11') or
                (copy(ListaTRansf.Strings[ind1],7,3) = 'A10') )    then
          begin
             objAux := TObjAux(ListaTransf.Objects[ind1]);
             with objAux do
             begin
                if valor = 0 then continue;
                TotAdiant  := TotAdiant + VALOR;
             end;
          end;
          INC(ind1,1);
       end;
       if totadiant = 0 then continue;
       ind1 := 0;
       while ind1 < ListaTransf.Count - 1 do
       begin
          if (ttrab = copy(ListaTRansf.Strings[ind1],3,4)) and
           ( (copy(ListaTRansf.Strings[ind1],7,3) = 'A07') or
                (copy(ListaTRansf.Strings[ind1],7,3) = 'A11') or
                (copy(ListaTRansf.Strings[ind1],7,3) = 'A10'))    then
          begin
               objAux := TObjAux(ListaTransf.Objects[ind1]);
               with objAux do
               begin
                  if valor = 0 then continue;
                  if TotAdiant <> 0 then
                  begin
                     tblMov_pgrc.Insert;
                     tblMov_pgrc.FieldByName('FORN').asString := 'CAIXA ECONOMICA FEDERAL ';
                     tblMov_pgrc.FieldByName('HIST').asString := TipoLancamento+Descricao;
                     tblMov_pgrc.FieldByName('DATA').value :=  dtaCredito;
                     tblMov_pgrc.FieldByName('DATA_EMI').value := dtaCredito;
                     tblMov_pgrc.FieldByName('VALOR').value :=  TotAdiant;
                     tblMov_pgrc.FieldByName('CREDITO').asString := Credito;
                     tblMov_pgrc.FieldByName('HIST').asString := TipoLancamento;
                     tblMov_pgrc.FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                     tblMov_pgrc.Post;
                    totadiant := 0;
                  end;
                  with tblMov_Fin do
                  begin
                    Insert;
                    FieldByName('DATA').value :=  dtaDebito;
                    FieldByName('DATA_EMI').value :=  dtaDebito;
                    FieldByName('VALOR').value :=  VALOR;
                    FieldByName('FORN').asString := 'CAIXA ECONOMICA FEDERAL ';
                    FieldByName('HIST').asString := 'PG FGTS '+Descricao;
                    FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                    Post;
                  end;
                  for ind2 := 0 to IndList.Count - 1 do
                  begin
                    oServ := TRegServico(ListaServico.Objects[integer(IndList[ind2])]);

                    with tblCentro do
                    begin
                      Insert;
                     FieldByName('DATA').value := dtaDebito;
                     FieldByName('NUM_MOD').value :=  oserv.NUMMOD;
                     FieldByName('CODSER').value :=   oServ.CODSER;
                     FieldByName('SETOR').value := oServ.SETOR;
                     FieldByName('GLEBA').value := oServ.CENTRO;
                     FieldByName('QUADRA').value := oServ.QUADRA;
                     if (copy(ListaTRansf.Strings[ind1],7,3) = 'A10') then
                         FieldByName('VALOR').value :=  oServ.SALARIO
                     else
                        FieldByName('VALOR').value :=  oServ.FGts;
                     FieldByName('ICODSER').asInteger := 5;
                     FieldByName('HISTORICO').asString := tipoLancamento+Descricao;
                     FieldByName('DOC').asString := 'SIST_RESC';
                     Post;
                    end;
                  end;
               end;
          end;
          INC(ind1,1);
       end;




    end;

    for ind := 0 to ListaTransf.Count - 1 do
    begin
       objAux := TObjAux(ListaTransf.Objects[ind]);
       objAux.IndList.Free;
       objAux.Free;
    end;
  end
finally
    with dmtrab do begin
      tblMov_pgrc.Active := false;
      tblMov_Fin.Active := false;
      tblCentro.Active := false;
      tblCentro.BeforePost := OldBeforeCentro;
      tblMov_PgRc.BeforePost := OldBeforePGRC;
      tblMov_Fin.BeforePost := OldBeforeFin;
    end;

    ReindexDBF(tblCentro);
    ReindexDBF(dmTRab.tblMov_fin);
    ReindexDBF(dmTRab.tblMov_Pgrc);

    //CrieIndexDBTrabalho(tblCentro);
    sbTRansfere.Enabled := false;
    Screen.Cursor := velhoCursor;
end;








end;







procedure TFrmRelClt.tblMovFinBeforePost(DataSet: TDataSet);
begin
  if not Trig_INC_PgRC(DataSet) then abort;
  if Uppercase((DataSet as TTable).TableName) = 'MOV_PGRC.DBF' then
      if not Pre_Inc_Mestre(DataSet) then abort;
  if Uppercase((DataSet as TTable).TableName) = 'MOV_FIN.DBF' then
      if not Pre_Inc_Det1(DataSet) then abort;
BeforePostGereMax_Id(DataSet);
end;

procedure TFrmRelClt.tblCtaCentroBeforePost(DataSet: TDataSet);
begin
  if (dmTRab.tblMov_pgrc.Eof and dmTRab.tblMov_pgrc.Bof) then
  begin
     Abort;
  end;
  if DataSet.State in [dsInsert,dsEdit] then
  with DataSet as TTable do
  begin

     if fieldbyName('VALOR').isnull then
     begin
       ShowMessage('Valor Nao Pode Ser Nulo');
       DataSet.Cancel;
       Abort;
     end;
      BeforePostGereMax_Id(DataSet);
     if FieldbyName('DOC').asString = '' then
        FieldbyName('DOC').asString := dmTRab.tblMov_pgrc.FieldbyName('DOC_FISC').asString;
     if DataSet.state in [dsInsert] then  FieldbyName('MOV_ID').asInteger := dmTRab.tblMov_pgrc.FieldbyName('MOV_ID').asInteger;
     if UPPERCASE(TableName) = 'CTACENTR.DBF' then
     begin
         if FieldbyName('DATA').isnull then
            FieldbyName('DATA').asDateTime := dmTRab.tblMov_pgrc.FieldbyName('DATA').asDateTime;
         FieldbyName('DBCR').asString := 'D';
     end;
  end;
end;






// funcões trigers
// geral
function TFrmRelClt.Trig_INC_PgRC(DataSet:TDataSet):boolean;

function GeraChavePrimaria(DataSet : TDataSet):integer;
var
PesqTable : TTable;
begin
  result := 0;
  with DataSet as TTable do
  begin
   pesqTable := TTable.Create(self);
   pesqTable.Name := 'tblPesq';
   pesqTable.DatabaseName := DataBaseName;
   pesqTable.TableName := TableName;
   pesqTable.IndexFiles.Assign(IndexFiles);
   if TableName = 'MOV_PGRC.DBF' then  pesqTable.IndexName := 'IPGRC7'
   else
    if TableName = 'MOV_FIN.DBF' then  pesqTable.IndexName := 'IFIN7'
    else
     if TableName = 'MOV_APRO.DBF' then  pesqTable.IndexName := 'IAPRO7'
     else
       if TableName = 'MOVFIN.DBF' then  pesqTable.IndexName := 'IMOV7'
     else
     begin
       ShowMessage(tableName + 'Nao reconhecido');
       PesqTable.Destroy;
       exit;
     end;
  end;
 try
  with PesqTable do
  begin
    Active := true;
     Last;
     if (not bof) then
         result := FieldByName('MOV_ID').asInteger;
     if result <> 0 then
       INC(result,1);
     active := false;
  end;
  finally
    PesqTable.Destroy;
  end;

end;

var

tultimo : integer;
begin
result := true;
tultimo := 0;
if DataSet.State in [dsInsert] then
begin
   try
     tultimo := GeraChavePrimaria(DataSet);
     if tultimo <> 0 then
        with DataSet do  FieldByName('MOV_ID').asInteger := tultimo
     else
        result := false;
    except
      result := false;
    end;
end;

end;





function TFrmRelClt.Pre_Inc_Mestre(DataSet:TDataSet):boolean;
var
temissor :string;
bMark : TBookMark;
//pos : Integer;
begin
result := true;
if not DataSet.Modified then exit;
if not (DataSet.State in [dsEdit,dsInsert]) then exit;
temissor := Ache_Emissor(DataSet.FieldbyName('CREDITO').asString);
DataSet.FieldbyName('EMISSOR').asString := temissor;

if (DataSet.State in [dsInsert]) then
begin
   DataSet.FieldByName('TIPO').asString := 'P';
  exit;
end;



end;


function TFrmRelClt.Pre_Inc_Det1(DataSet:TDataSet):boolean;
var
tmestre : integer;
begin
result := true;
// irá funcionar como no pós
{with DataSet do
begin
  if (DataSet.State in [dsEdit]) then exit;

  FieldbyName('TP_FIN').asBoolean := true;
  FieldbyName('TIPO').asString := 'P';
  if FieldbyName('HIST').asString = '' then
           FieldbyName('HIST').asString := 'PAGAMENTO';
  FieldbyName('DEBITO').asString := dmTRab.tblMov_pgrc.FieldbyName('CREDITO').asString;
  FieldbyName('CREDITO').asString := '00';
  fieldbyName('DOC_FISC').asString:= dmTRab.tblMov_pgrc.FieldbyName('DOC_FISC').asString;
  fieldbyName('DATA_EMI').asDateTime := dmTRab.tblMov_pgrc.FieldbyName('DATA_EMI').asDateTime;
  fieldbyName('EMISSOR').asString:= dmTRab.tblMov_pgrc.FieldbyName('EMISSOR').asString;
  fieldbyName('VENC').asDateTime := FieldbyName('DATA').asDateTime;
  tmestre := dmTRab.TblMov_PGRC.FieldbyName('MOV_ID').asInteger;
  fieldbyName('OUTRO_ID').asInteger := tmestre;
end;


end;


function TFrmRelClt.Pre_Inc_Finan(DataSet:TDataSet):boolean;
var
tmestre : integer;
begin
result := true;
// irá funcionar como no pós
with DataSet do
begin
  if DataSet.State in [dsInsert] then
  begin
     FieldbyName('TP_FIN').asBoolean := true;
     FieldbyName('TIPO').asString := 'P';
     FieldbyName('CREDITO').asString := '00';
  end;
end;
end;


function CLTInforme(tcod:string):TObjCLTINFO;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
 tactive : boolean;
begin
 result := TobjCLTINFO.Create;
 with DmTrab.tblCLTCad do
 begin
  tactive := active;
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'ICLTC1';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('CODCAD').AsString := tcod;
 if GotoKey  then
 begin
    result.tcentro := FieldbyName('GLECAD').AsString;
    result.demi := FieldbyName('DEMI').asDateTime;
    result.tsetor := SetorAtual(result.tcentro);
    result.mensalista := false;
    if uppercase(trim(fieldbyName('MENSALISTA').asString)) = 'X' then
        result.mensalista := true;
 end;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
  active := tActive;
 end;
end;

function TFrmRelCLT.PesqAdiantDemitido(mov_fin,mov_pgrc:TTable;objAux : TobjAux) : double;
var
tdataPadrao : TDateTime;
tadiant : double;
tsetor : string;
encontro : Boolean;
begin
  result := 0;
  with QrAdiantDemitidos do
  begin
    ParambyName('PData1').AsDateTime := oAtualFolha.inicio;
    ParambyName('PData2').AsDateTime := ultimodiames(dtData1.date);
    ParambyName('PTRAB').AsString := objAux.TRAB;
    active := true;
  end;
  tdataPadrao := 0;
  tadiant := 0;
  if not QrAdiantDemitidos.eof then
  begin
      if (not QrAdiantDemitidos.FieldbyName('DATA').isnull) and
         not( QrAdiantDemitidos.FieldbyName('tadiant').isnull)  then
      begin
         tdataPadrao :=  QrAdiantDemitidos.FieldbyName('DATA').Value;
         tadiant :=   QrAdiantDemitidos.FieldbyName('tAdiant').Value;
      end;
  end;
  QrAdiantDemitidos.active := false;
  // Inserir a Questão do Adiantamento a demitidos
  if tadiant <> 0 then
  begin
     with Mov_fin do
     begin
       setkey;
       FieldbyName('DOC').asstring := 'SIST_RESC';
       FieldbyName('DATA').asDateTime := tdatapadrao;  // data  do adiantamento
       gotonearest;
       tsetor := trim(objaux.Descricao);
       encontro := false;
       while    (FieldbyName('DATA').asDateTime < (tdataPadrao + 3) ) and
            (result < tadiant) and  (not eof) do
       begin
          // verifica primeiro se o registro dos demitidos está
          if (FieldbyName('DOC_FISC').asstring <> 'SIST_RESC') then
          begin
             next;
             continue;
          end;
          if   (pos('['+objaux.TRAB+']',FieldbyName('HIST').asString ) <> 0) and
                  (FieldByName('DEBITO').asString = objAux.Credito)    then
          begin
            encontro := true;
            if (FieldbyName('VALOR').asFloat <> tadiant) and
               (not FieldByName('CREDITO').isnull) and (copy(FieldByName('CREDITO').asString,1,2) <> '00') then
            begin
               result := -1;
               ShowMessage('Operação Abortada para '+objAux.Descricao+ ' Vlr Adiant. já Lançado Difere do Encontrado');
               break;
            end;
            if (FieldbyName('VALOR').asFloat <> tadiant)  then
            begin
               if MessageDlg(objAux.Descricao+ ' Vlr Adiant Difere do Encontrado. Altera'+'?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
               begin
                  edit;
                  fieldbyName('OUTRO_ID').asInteger := Mov_pgrc.fieldbyName('MOV_ID').asInteger;
                  result := FieldbyName('VALOR').asFloat;
                  post;
                  break;
               end
               else
               begin
                  edit;
                  fieldbyName('OUTRO_ID').asInteger := Mov_pgrc.fieldbyName('MOV_ID').asInteger;
                  FieldbyName('VALOR').asFloat := tadiant;
                  result := FieldbyName('VALOR').asFloat;
                  post;
                  break;
               end;
            end;
            edit;
            fieldbyName('OUTRO_ID').asInteger := Mov_pgrc.fieldbyName('MOV_ID').asInteger;
            result := FieldbyName('VALOR').asFloat;
            post;
            break;
          end;
          next;
       end;
       if not encontro then
       begin

       end;
     end;
  end;
end;

 }


end.
