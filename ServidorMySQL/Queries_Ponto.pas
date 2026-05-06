unit Queries_Ponto;

interface
uses Windows, Messages, Classes, SysUtils
  ;//,AsyncCalls, ActiveX;

 type
 TObjPonto = class(TObject)
    semana: TDate;
    inicio_semana: TDate;
    fim_semana: TDate;
    temDomingo: boolean;
    IndDomingo: integer;
    Horas_Padrao: currency;
    NDias: integer;
    DiaInicial: integer;
    DiaFinal: integer;
  end;

  function StrPegPontoAtividades(inicio, fim: TDateTime): String;

const
{$IFDEF MLSA}
  _DIADASEMANA = 'Quinta';
  _DIAFIMDASEMANA = 'Quarta';

{$ELSE}
{$IFDEF RENATO}
  _DIADASEMANA = 'Quinta';
  _DIAFIMDASEMANA = 'Quarta';
{$ELSE}
  _DIADASEMANA = 'Quinta';
  _DIAFIMDASEMANA = 'Quarta';

{$ENDIF}
{$ENDIF}



implementation

function DiadaSemana(tdata: TDateTime): string;
var
  Dias: array [1 .. 7] of string;
begin
  result := '';
  if tdata = 0 then
    exit;
  Dias[1] := 'Domingo';
  Dias[2] := 'Segunda';
  Dias[3] := 'Terca';
  Dias[4] := 'Quarta';
  Dias[5] := 'Quinta';
  Dias[6] := 'Sexta';
  Dias[7] := 'Sabado';
  result := Dias[(DayofWeek(tdata))]
end;

function DiaFinaldoPonto(tdata: TDateTime; tconst: string): TDate;
begin
  result := tdata;
  while (UpperCase(DiadaSemana(result)) <> UpperCase(tconst)) do // Wednesday"
    result := result + 1;
end;
function DiadoPonto(tdata: TDateTime; tconst: string): TDate;

begin
  result := tdata;
  while (UpperCase(DiadaSemana(result)) <> UpperCase(tconst)) do // Wednesday"
    result := result - 1;
end;


function Peg_Ponto_LongoPeriodo(tdata, tdata2: TDateTime): TList;
var
  ano, mes, dia: word;
  inicio, fim: TDate;
  objPonto: TObjPonto;
  i, ind_semana, j: integer;
begin
  result := TList.create;
  // DecodeDate(tdata,ano,mes,dia);
  inicio := tdata; // ENCodeDate(ano,mes,1);

  fim := DiaFinaldoPonto(tdata2, _DIAFIMDASEMANA);

  tdata := DiadoPonto(tdata, _DIADASEMANA);

  while (tdata <= fim) do
  begin
    objPonto := TObjPonto.create;
    with objPonto do
    begin
      semana := tdata;
      temDomingo := false;
      IndDomingo := 0;
      inicio_semana := tdata;
      Horas_Padrao := 44;
      NDias := 0;
      fim_semana := inicio_semana + 6;
      ind_semana := 1;
      if inicio > inicio_semana then
        inicio_semana := inicio;
      if tdata2 < fim_semana then
        fim_semana := tdata2;
      NDias := round(fim_semana - inicio_semana) + 1;
      DiaInicial := (7 - NDias) + 1;
      if ((fim_semana = tdata2) and (NDias <> 7)) then
        DiaInicial := 1;
      DiaFinal := DiaInicial + NDias - 1;
      while ((inicio_semana + IndDomingo) <= fim_semana) and (not temDomingo) do
      begin
        if DiadaSemana(inicio_semana + IndDomingo) = 'Domingo' then
        begin
          temDomingo := true;
          break;
        end;
        inc(IndDomingo, 1);
      end;
      if (inicio_semana < strtodate('29/02/2012')) then
      begin
        if (not temDomingo) then
          IndDomingo := 0
        else
          IndDomingo := DiaInicial + IndDomingo;
      end
      else
      begin
        if (not temDomingo) then
          IndDomingo := -1
        else
          IndDomingo := DiaInicial + IndDomingo;
      end;

    end;
    result.add(objPonto);
    tdata := tdata + 7;
  end;

  for i := 0 to result.Count - 1 do
  begin
    objPonto := result[i];
    with objPonto do
    begin
      if (((i = (result.Count - 1)) or (i = 0)) and temDomingo) then
      begin
        j := 0;
        Horas_Padrao := 0;
        while (inicio_semana + j) <= fim_semana do
        begin
          if DiadaSemana(inicio_semana + j) <> 'Domingo' then
            if DiadaSemana(inicio_semana + j) = 'Sabado' then
              Horas_Padrao := Horas_Padrao + 4
            else
              Horas_Padrao := Horas_Padrao + 8;
          inc(j, 1);
        end;
      end;
    end;
  end;
end;





function StrPegPontoAtividades(inicio, fim: TDateTime): String;
var
  Campo_Mov: TList;
  oPonto: TObjPonto;
  i: Integer;
  str: string;
  dias: Integer;
  ListaDiasIniciais: TStrings;
  vet_Sabado: TStrings;
  icasesabado, efetivasabado: string;
  anomes, iniciostr, fimstr: string;
  mindata, maxdata, okdata: string;
  where_datas1, where_datas2: string;
begin

  result := '';
  vet_Sabado := TStringList.Create;
  for i := 1 to 4 do
    vet_Sabado.Add(' ' + inttostr(i));
  for i := 1 to 9 do
    vet_Sabado.Add('.' + inttostr(i));
  for i := 1 to 4 do
    vet_Sabado.Add('C' + inttostr(i));

  icasesabado := '';
  for i := 0 to vet_Sabado.Count - 1 do
  begin
    icasesabado := icasesabado + 'DIA3=' + QuotedStr(vet_Sabado[i]) + ',2,';
  end;
  icasesabado := icasesabado + '1';

  efetivasabado := 'ALLTRIM(DIA3)=''X'',2,1';

  Campo_Mov := Peg_Ponto_LongoPeriodo(inicio, fim);
  oPonto := TObjPonto(Campo_Mov[0]);
  ListaDiasIniciais := TStringList.Create;
  for i := 0 to 6 do
  begin
    ListaDiasIniciais.Add(' ON DIA' + inttostr(i + 1) + ' =  c' +
      inttostr(i + 1) + '.INDCOD ')
  end;

  dias := trunc(inicio - oPonto.semana);
  if (dias <> 0) then
  begin
    for i := 0 to dias - 1 do
    begin
      ListaDiasIniciais[i] := ' ON IIF(DATA = {' + formatDateTime('mm/dd/yyyy',
        TObjPonto(Campo_Mov[0]).semana) + '},'''', DIA' + inttostr(i + 1) +
        ') =  c' + inttostr(i + 1) + '.INDCOD ';
    end;
  end;

  dias := trunc(fim - TObjPonto(Campo_Mov[Campo_Mov.Count - 1]).semana);

  if dias < 6 then
  begin
    for i := (dias + 1) to 6 do
    begin
      if (Pos(formatDateTime('mm/dd/yyyy', TObjPonto(Campo_Mov[0]).semana),
        ListaDiasIniciais[i]) > 0) then
      begin
        // caso muito raro do memso dia da semana estar fora da primeira e da ultima semana...
        ListaDiasIniciais[i] := ' ON IIF((DATA = {' +
          formatDateTime('mm/dd/yyyy', TObjPonto(Campo_Mov[0]).semana) +
          '}) or ' + ' (DATA = {' + formatDateTime('mm/dd/yyyy',
          TObjPonto(Campo_Mov[Campo_Mov.Count - 1]).semana) + '}),'''', DIA' +
          inttostr(i + 1) + ') =  c' + inttostr(i + 1) + '.INDCOD ';
      end
      else
        ListaDiasIniciais[i] := ' ON IIF(DATA = {' +
          formatDateTime('mm/dd/yyyy', TObjPonto(Campo_Mov[Campo_Mov.Count - 1])
          .semana) + '},'''', DIA' + inttostr(i + 1) + ') =  c' +
          inttostr(i + 1) + '.INDCOD ';
    end;

  end;

  /// condiçao do whre
  where_datas1 := '';
  dias := trunc(inicio - oPonto.semana);
  if (dias <> 0) then
  begin
    where_datas1 := 'DATA =' + '{' + formatDateTime('mm/dd/yyyy',
      TObjPonto(Campo_Mov[0]).semana) + '} ';
    for i := dias to 6 do
    begin
      where_datas1 := where_datas1 + ' AND ' + 'DIA' + inttostr(i + 1) + '=' +
        QuotedStr('');
    end;
    where_datas1 := ' (NOT(' + where_datas1 + ')) ';
  end;

  where_datas2 := '';
  dias := trunc(fim - TObjPonto(Campo_Mov[Campo_Mov.Count - 1]).semana);

  if dias < 6 then
  begin
    where_datas2 := 'DATA =' + '{' + formatDateTime('mm/dd/yyyy',
      TObjPonto(Campo_Mov[Campo_Mov.Count - 1]).semana) + '} ';

    for i := 0 to dias do
    begin
      where_datas2 := where_datas2 + ' AND ' + 'DIA' + inttostr(i + 1) + '=' +
        QuotedStr('');
    end;
    where_datas2 := ' (NOT(' + where_datas2 + ')) ';
  end;

  anomes := QuotedStr(formatDateTime('yyyymm', fim));

  iniciostr := ' {' + formatDateTime('mm/dd/yyyy', inicio) + '} ';
  fimstr := ' {' + formatDateTime('mm/dd/yyyy', fim) + '} ';

  mindata := ' (iif(((c1.HORAS <> 0) or (c1.HORAS <> NULL)) and (data >=' +
    iniciostr +
    ') ,data,iif(((c2.HORAS <> 0) or (c2.HORAS <> NULL)) and (data+1 >=' +
    iniciostr + '),data+1,' +
    'iif(((c3.HORAS <> 0) or (c3.HORAS <> NULL)) and (data+2 >=' + iniciostr +
    '),data+2,' + 'iif( ((c4.HORAS <> 0) or (c4.HORAS <> NULL)) and  (data+3 >='
    + iniciostr + ')  ,data+3,' +
    'iif(((c5.HORAS <> 0) or (c5.HORAS <> NULL)) and (data+4 >=' + iniciostr +
    '),data+4,iif(((c6.HORAS <> 0) or (c6.HORAS <> NULL)) and (data+5 >=' +
    iniciostr + ') ,data+5,iif(((c7.HORAS <> 0) or (c7.HORAS <> NULL)),data+6,'
    + iniciostr + ')))))))) as INICIO ';

  maxdata := '(iif( ((c7.HORAS <> 0) or (c7.HORAS <> NULL)) and (data+6 <=' +
    fimstr + ') ,data+6,iif( ((c6.HORAS <> 0) or (c6.HORAS <> NULL))  and (data+5 <='
    + fimstr + ') ,data+5,' +
    'iif( ((c5.HORAS <> 0) or (c5.HORAS <> NULL)) and (data+4 <=' + fimstr +
    ') ,data+4,' +
    'iif( ((c4.HORAS <> 0) or (c4.HORAS <> NULL))  and (data+3 <=' + fimstr +
    '),data+3,' + 'iif( ((c3.HORAS <> 0) or (c3.HORAS <> NULL)) and  (data+2 <='
    + fimstr +
    ') ,data+2,iif( ((c2.HORAS <> 0) or (c2.HORAS <> NULL)) and (data+1 <=' +
    fimstr + '),data+1,iif( ((c1.HORAS <> 0) or (c1.HORAS <> NULL)) and (data >='
    + iniciostr + '),data,' + iniciostr + ')))))))) as FIM ';

  str := 'SELECT  p.trab, ' + anomes +
    ' as anomes,p.noturno, p.codser,p.num_mod,p.fazmov as gleba,p.setor,p.bl as quadra,p.OK, '
    + mindata + ',' + maxdata + ',' + ' SUM(p.QUANT) as QUANT,'
  // + mindata + ',' + ' SUM(p.QUANT) as QUANT,'
    + ' SUM(c1.HORAS) as h1,  SUM(c2.HORAS) as h2, SUM((c3.HORAS/ icase(' +
    efetivasabado + '))) as h3, ' +
    ' SUM(c4.HORAS) as h4, SUM(c5.HORAS) as h5, SUM(c6.HORAS) as h6, SUM(c7.HORAS) as h7 ,'

    + ' SUM(c1.FATOR) as d1, SUM(c2.FATOR)as d2, SUM((c3.FATOR * icase(' +
    icasesabado + '))) as d3, SUM(c4.FATOR) as d4, ' +
    ' SUM(c5.FATOR) as d5, SUM(c6.FATOR) as d6, SUM(c7.FATOR) as d7 ,' +
    ' SUM(c1.H_NORMAL) as fe1, SUM(c2.H_NORMAL) as fe2, SUM(c3.H_NORMAL) as fe3, SUM(c4.H_NORMAL) as fe4, SUM(c5.H_NORMAL) '
    + ' as fe5, SUM(c6.H_NORMAL) as fe6, SUM(c7.H_NORMAL) as fe7 ,' +
    ' SUM(c1.X_HORAS) as hx1, SUM(c2.X_HORAS) hx2, SUM(c3.X_HORAS) as hx3, SUM(c4.X_HORAS) as hx4, SUM(c5.X_HORAS)'
    + ' as hx5, SUM(c6.X_HORAS) as hx6, SUM(c7.X_HORAS) as hx7,  '

  /// gratificações         Horas50
  /// AD1
  /// efetivas
  /// diarias
  /// horasfe

    + ' SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c1.HORAS)  ,0,ROUND((c1.HORAS  * (g.percent / 100) ),6)) as numeric(8,6))) AS AD1, '
    + 'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c2.HORAS) ,0,ROUND((c2.HORAS  * (g.percent / 100) ),6)) as numeric(8,6)) )AS AD2, '
    + 'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c3.HORAS) ,0,ROUND(((c3.HORAS/ icase('
    + efetivasabado + ')) * ' +
    '(g.percent / 100)),6 ))as numeric(8,6) ))AS AD3, ' +
    'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c4.HORAS),0,ROUND((c4.HORAS  * (g.percent / 100) ),6))as numeric(8,6) )) AS AD4, '
    + 'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c5.HORAS) ,0,ROUND((c5.HORAS  * (g.percent / 100) ),6))as numeric(8,6) )) AS AD5, '
    + 'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c6.HORAS),0,ROUND((c6.HORAS  * (g.percent / 100) ),6))as numeric(8,6) )) AS AD6, '
    + 'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c7.HORAS),0,ROUND((c7.HORAS  * (g.percent / 100) ),6))as numeric(8,6) )) AS ad7 '

    + ' FROM  CLTPONTO as p ' + ' LEFT JOIN CLTCODIG as c1 ' + ListaDiasIniciais
    [0] + ' LEFT JOIN CLTCODIG as c2 ' + ListaDiasIniciais[1] +
    ' LEFT JOIN CLTCODIG as c3 ' + ListaDiasIniciais[2] +
    ' LEFT JOIN CLTCODIG as c4 ' + ListaDiasIniciais[3] +
    ' LEFT JOIN CLTCODIG as c5 ' + ListaDiasIniciais[4] +
    ' LEFT JOIN CLTCODIG as c6 ' + ListaDiasIniciais[5] +
    ' LEFT JOIN CLTCODIG as c7 ' + ListaDiasIniciais[6] +
    ' LEFT JOIN GRATIF as g ' + ' ON (p.CODSER = g.CODSER) '

    + ' WHERE      (p.data >= {' + formatDateTime('mm/dd/yyyy',
    TObjPonto(Campo_Mov[0]).semana) + '}) and ' + ' (p.data <= {' +
    formatDateTime('mm/dd/yyyy', TObjPonto(Campo_Mov[Campo_Mov.Count - 1])
    .semana) + '}) ';
  if where_datas1 <> '' then
    str := str + ' AND ' + where_datas1;
  if where_datas2 <> '' then
    str := str + ' AND ' + where_datas2;

  str := str +
    ' GROUP BY p.TRAB,p.noturno, anomes, p.codser,p.num_mod,gleba,p.setor,quadra,INICIO,fim,p.ok  '
    + ' ORDER BY p.TRAB,p.noturno';

  try
    result := str; // DEvolveQuery(str, dmadofinan.PATH_TRABALHO, '', result);

  except
   // ShowMessage('Erro Pesquisa perido mes');
    result := '';
  end;

end;


end.
