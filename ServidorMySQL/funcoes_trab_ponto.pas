unit funcoes_trab_ponto;

interface

uses Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, AdoInt, AdoDb, DB, DBXJSON, funcoes_uti, classes_uti, ExtCtrls,
  DateUtils,
  System.JSON, funcoes_server, funcoes_trab_cliente;

type
  TPesquisaPonto = class(TComponent)
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;

    function PegCltPontoSalario(inicio, fim: TDateTime): TADODataSet;

  end;

implementation

uses u_dmadofinan;

{ TPesquisaPonto }

constructor TPesquisaPonto.Create(AOwner: TComponent);
begin
  inherited;

end;

destructor TPesquisaPonto.Destroy;
begin

  inherited;
end;

function TPesquisaPonto.PegCltPontoSalario(inicio, fim: TDateTime): TADODataSet;
var
  Campo_Mov: TList;
  oPonto: TObjPonto;
  i: integer;
  str: string;
  dias: integer;
  ListaDiasIniciais: TStrings;
  vet_Sabado: TStrings;
  icasesabado, efetivasabado: string;
  diariastr: string;
  mesanostr: string;
begin

  result := TADODataSet.Create(nil);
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

  mesanostr := ' SUBS(DTOS(' +
    ' iif( (c1.FATOR <> null) or (c1.FATOR <> 0),p.DATA,' +
    'iif((c2.FATOR <> null) or (c2.FATOR <> 0),p.DATA+1,' +
    'iif((c3.FATOR <> null) or (c3.FATOR <> 0),p.DATA+2,' +
    'iif((c4.FATOR <> null) or (c4.FATOR <> 0),p.DATA+3,' +
    'iif((c5.FATOR <> null) or (c5.FATOR <> 0),p.DATA+4,' +
    'iif((c6.FATOR <> null) or (c6.FATOR <> 0),p.DATA+5,' +
    'iif((c7.FATOR <> null) or (c7.FATOR <> 0),p.DATA+6,CTOD(''''))))))))),1,6) ';

  // str := 'SELECT ' + mesanostr + ' as anomes, p.trab,p.noturno, ' +
  str := 'SELECT  p.trab,p.noturno, ' +
    ' CAST( (SUM(c1.HORAS) + SUM(c2.HORAS) + SUM((c3.HORAS/ icase(' +
    efetivasabado + '))) + ' +
    'SUM(c4.HORAS)+SUM(c5.HORAS)+SUM(c6.HORAS)+SUM(c7.HORAS)) as NUMERIC(8,3) ) Efetivas ,'

    + ' ROUND((SUM(c1.FATOR) + SUM(c2.FATOR) + SUM((c3.FATOR * icase(' +
    icasesabado + '))) + SUM(c4.FATOR) ' +
    '+SUM(c5.FATOR)+SUM(c6.FATOR)+SUM(c7.FATOR) ),3 ) as Diarias ,' +
    ' ROUND((SUM(c1.H_NORMAL) +SUM(c2.H_NORMAL) + SUM(c3.H_NORMAL)  + SUM(c4.H_NORMAL)+SUM(c5.H_NORMAL)'
    + '+SUM(c6.H_NORMAL)+SUM(c7.H_NORMAL)),2 )HorasFe ,' +
    ' ROUND((SUM(c1.X_HORAS) +SUM(c2.X_HORAS) + SUM(c3.X_HORAS)  + SUM(c4.X_HORAS)+SUM(c5.X_HORAS)'
    + '+SUM(c6.X_HORAS)+SUM(c7.X_HORAS)),2) Horas50, '

  /// gratificações

  ///
  { + ' CAST((SUM(iif(EMPTY(g.codser) or EMPTY(c1.HORAS)  ,0,ROUND((c1.HORAS  * (g.percent / 100) ),3))) + '
    + 'SUM(iif(EMPTY(g.codser) or EMPTY(c2.HORAS) ,0,ROUND((c2.HORAS  * (g.percent / 100) ),3))) +'
    + 'SUM(iif(EMPTY(g.codser) or EMPTY(c3.HORAS) ,0,ROUND(((c3.HORAS/ icase('
    + efetivasabado + ')) * ' + '(g.percent / 100)),3 ))) + ' +
    'SUM(iif(EMPTY(g.codser) or EMPTY(c4.HORAS),0,ROUND((c4.HORAS  * (g.percent / 100) ),3))) + '
    + 'SUM(iif(EMPTY(g.codser) or EMPTY(c5.HORAS) ,0,ROUND((c5.HORAS  * (g.percent / 100) ),3))) + '
    + 'SUM(iif(EMPTY(g.codser) or EMPTY(c6.HORAS),0,ROUND((c6.HORAS  * (g.percent / 100) ),3))) + '
    + 'SUM(iif(EMPTY(g.codser) or EMPTY(c7.HORAS),0,ROUND((c7.HORAS  * (g.percent / 100) ),3))))as NUMERIC(8,4) )as DIAS_ADC '
   }

   + ' SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c1.HORAS)  ,0,ROUND((c1.HORAS  * (g.percent / 100) ),3)) as numeric(6,4))) AS AD1, '
    + 'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c2.HORAS) ,0,ROUND((c2.HORAS  * (g.percent / 100) ),3)) as numeric(6,4)) )AS AD2, '
    + 'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c3.HORAS) ,0,ROUND(((c3.HORAS/ icase('
    + efetivasabado + ')) * ' + '(g.percent / 100)),3 ))as numeric(6,4) ))AS AD3, ' +
    'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c4.HORAS),0,ROUND((c4.HORAS  * (g.percent / 100) ),3))as numeric(6,4) )) AS AD4, '
    + 'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c5.HORAS) ,0,ROUND((c5.HORAS  * (g.percent / 100) ),3))as numeric(6,4) )) AS AD5, '
    + 'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c6.HORAS),0,ROUND((c6.HORAS  * (g.percent / 100) ),3))as numeric(6,4) )) AS AD6, '
    + 'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c7.HORAS),0,ROUND((c7.HORAS  * (g.percent / 100) ),3))as numeric(6,4) )) AS ad7 '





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
    .semana) + '}) '
  // + ' AND (' + mesanostr + ' <> '''' ) ' +
    + ' GROUP BY p.TRAB,p.noturno ' + ' ORDER BY p.TRAB ';
  // + ' AND (' + mesanostr + ' <> '''' ) ' +
  // ' GROUP BY p.TRAB,anomes,p.noturno ' + ' ORDER BY p.TRAB ';

  try
    result := DEvolveQuery(str, dmadofinan.PATH_TRABALHO, '', result);

  except
    ShowMessage('Erro Pesquisa perido mes');
    result := nil;
  end;

end;


end.





{
  function TPesquisaPonto.PegCltPonto(inicio, fim: TDateTime): TADODataSet;
  var
  Campo_Mov: TList;
  oPonto: TObjPonto;
  i: integer;
  str: string;
  dias: integer;
  ListaDiasIniciais: TStrings;
  vet_Sabado: TStrings;
  icasesabado, efetivasabado: string;
  diariastr: string;
  mesanostr: string;
  begin

  result := TADODataSet.Create(nil);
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
  ListaDiasIniciais[i] := ' ON IIF(DATA = {' +
  formatDateTime('mm/dd/yyyy', TObjPonto(Campo_Mov[0]).semana)
  + '],'''', DIA' + inttostr(i + 1) + ') =  c' + inttostr(i + 1) +
  '.INDCOD ';
  end;
  end;

  dias := trunc(fim - TObjPonto(Campo_Mov[Campo_Mov.Count - 1]
  ).semana);

  if dias < 6 then
  begin
  for i := (dias + 1) to 6 do
  begin
  if (Pos(formatDateTime('mm/dd/yyyy', TObjPonto(Campo_Mov[0]).semana),
  ListaDiasIniciais[i]) > 0) then
  begin
  // caso muito raro do memso dia da semana estar fora da primeira e da ultima semana...
  ListaDiasIniciais[i] := ' ON IIF((DATA = {' +
  formatDateTime('mm/dd/yyyy', TObjPonto(Campo_Mov[0]).semana)
  + ']) or ' + ' (DATA = {' +
  formatDateTime('mm/dd/yyyy',
  TObjPonto(Campo_Mov[Campo_Mov.Count - 1]).semana) + ']),'''', DIA' +
  inttostr(i + 1) + ') =  c' + inttostr(i + 1) + '.INDCOD ';
  end
  else
  ListaDiasIniciais[i] := ' ON IIF(DATA = {' +
  formatDateTime('mm/dd/yyyy',
  TObjPonto(Campo_Mov[Campo_Mov.Count - 1]).semana) + '],'''', DIA' +
  inttostr(i + 1) + ') =  c' + inttostr(i + 1) + '.INDCOD ';
  end;

  end;

  mesanostr := ' SUBS(DTOS(' +
  ' iif( (c1.FATOR <> null) or (c1.FATOR <> 0),p.DATA,' +
  'iif((c2.FATOR <> null) or (c2.FATOR <> 0),p.DATA+1,' +
  'iif((c3.FATOR <> null) or (c3.FATOR <> 0),p.DATA+2,' +
  'iif((c4.FATOR <> null) or (c4.FATOR <> 0),p.DATA+3,' +
  'iif((c5.FATOR <> null) or (c5.FATOR <> 0),p.DATA+4,' +
  'iif((c6.FATOR <> null) or (c6.FATOR <> 0),p.DATA+5,' +
  'iif((c7.FATOR <> null) or (c7.FATOR <> 0),p.DATA+6,CTOD(''''))))))))),1,6) ';

  str := 'SELECT ' + mesanostr + ' as anomes, p.trab,p.noturno, ' +
  ' CAST( (SUM(c1.HORAS) + SUM(c2.HORAS) + SUM((c3.HORAS/ icase(' +
  efetivasabado + '))) + ' +
  'SUM(c4.HORAS)+SUM(c5.HORAS)+SUM(c6.HORAS)+SUM(c7.HORAS)) as NUMERIC(8,4) ) Efetivas ,'

  + ' CAST((SUM(c1.FATOR) + SUM(c2.FATOR) + SUM((c3.FATOR * icase(' +
  icasesabado + '))) + SUM(c4.FATOR) ' +
  '+SUM(c5.FATOR)+SUM(c6.FATOR)+SUM(c7.FATOR) ) as NUMERIC(8,4) ) as Diarias ,'
  + ' CAST((SUM(c1.H_NORMAL) +SUM(c2.H_NORMAL) + SUM(c3.H_NORMAL)  + SUM(c4.H_NORMAL)+SUM(c5.H_NORMAL)'
  + '+SUM(c6.H_NORMAL)+SUM(c7.H_NORMAL)) as NUMERIC(8,2) )HorasFe ,' +
  ' CAST((SUM(c1.X_HORAS) +SUM(c2.X_HORAS) + SUM(c3.X_HORAS)  + SUM(c4.X_HORAS)+SUM(c5.X_HORAS)'
  + '+SUM(c6.X_HORAS)+SUM(c7.X_HORAS)) as Numeric(8,2)) Horas50, '

  /// gratificações

  ///
  + ' CAST((SUM(iif(EMPTY(grat.codser) or EMPTY(c1.HORAS)  ,0,ROUND((c1.HORAS  * (Grat.percent / 100) ),3))) + '
  + 'SUM(iif(EMPTY(grat.codser) or EMPTY(c2.HORAS) ,0,ROUND((c2.HORAS  * (Grat.percent / 100) ),3))) +'
  + 'SUM(iif(EMPTY(grat.codser) or EMPTY(c3.HORAS) ,0,ROUND(((c3.HORAS/ icase('
  + efetivasabado + ')) * ' + '(Grat.percent / 100)),3 ))) + ' +
  'SUM(iif(EMPTY(grat.codser) or EMPTY(c4.HORAS),0,ROUND((c4.HORAS  * (Grat.percent / 100) ),3))) + '
  + 'SUM(iif(EMPTY(grat.codser) or EMPTY(c5.HORAS) ,0,ROUND((c5.HORAS  * (Grat.percent / 100) ),3))) + '
  + 'SUM(iif(EMPTY(grat.codser) or EMPTY(c6.HORAS),0,ROUND((c6.HORAS  * (Grat.percent / 100) ),3))) + '
  + 'SUM(iif(EMPTY(grat.codser) or EMPTY(c7.HORAS),0,ROUND((c7.HORAS  * (Grat.percent / 100) ),3))))as NUMERIC(8,4) )as DIARIAS_ADC '

  + ' FROM  CLTPONTO as p '
  + ' LEFT JOIN CLTCODIG as c1 ' + ListaDiasIniciais[0]
  + ' LEFT JOIN CLTCODIG as c2 ' + ListaDiasIniciais[1]
  + ' LEFT JOIN CLTCODIG as c3 ' + ListaDiasIniciais[2]
  + ' LEFT JOIN CLTCODIG as c4 ' + ListaDiasIniciais[3]
  + ' LEFT JOIN CLTCODIG as c5 ' + ListaDiasIniciais[4]
  + ' LEFT JOIN CLTCODIG as c6 ' + ListaDiasIniciais[5]
  + ' LEFT JOIN CLTCODIG as c7 ' + ListaDiasIniciais[6]
  + ' LEFT JOIN GRATIF as grat ' + ' ON (p.CODSER = grat.CODSER) '

  + ' WHERE      (p.data >= {' +
  formatDateTime('mm/dd/yyyy', TObjPonto(Campo_Mov[0]).semana)
  + ']) and ' + ' (p.data <= {' +
  formatDateTime('mm/dd/yyyy',
  TObjPonto(Campo_Mov[Campo_Mov.Count - 1]).semana) + ']) '
  + ' AND (' + mesanostr + ' <> '''' ) ' +
  ' GROUP BY p.TRAB,anomes,p.noturno ' + ' ORDER BY p.TRAB ';

  try
  result := DEvolveQuery(str, dmadofinan.PATH_TRABALHO, '', result);

  except
  ShowMessage('Erro Pesquisa perido mes');
  result := nil;
  end;


  end;
}
