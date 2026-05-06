unit funcoes_ponto;

interface

uses Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, AdoInt, AdoDb, DB, DBXJSON, funcoes_uti, classes_uti, ExtCtrls,
  DateUtils,
  System.JSON, funcoes_server, funcoes_trab_cliente;

type

  TobjMeses = Class(TObject)
    primeirodia, ultimodia: Tdate;
    anomes: string;
  End;

  TobjSalario = Class(TObject)
    salbase, diareal: double;
  End;

  TPesquisaPonto = class(TComponent)
  private
    FIncluiDemitidos : Boolean;
    adocltCad: TadoDataSet;
    adocltreaj: TadoDataSet;
    // adoGratif: TadoDataSet;
    ofolha: TAtualizaFolha_Cliente;
    function Domingo_HExtra(thoras, tsal: double): double;

    function Normal_HExtra(thoras, tsal: double): double;

    function Noturno_HExtra(thoras, tsal: double): double;

    function PegMeses(data1, data2: Tdate): TList;

    function SalBaseCalc(ttrab: string; anomes: string; listadata: TList;
      adocltreaj: TadoDataSet): TobjSalario;

    // function salbase(ttrab: string; anomes: string; listadata: TList;
    // adocltreaj: TadoDataSet): TobjSalario;

    function PegCltPontoSalario(inicio, fim: TDateTime): TadoDataSet;
    function PegPontoAtividades(inicio, fim: TDateTime): TadoDataSet;


  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    function SalariosTrab(inicio, fim: TDateTime): TadoDataSet;
    function SalariosAtividade(inicio, fim: TDateTime): TadoDataSet;
    function OrganizeAtividade(adoFolhaCalc: TadoDataSet): TadoDataSet;
 //  published
    property IncluiDemitidos : Boolean read FIncluiDemitidos write FIncluiDemitidos;

  end;



implementation

uses u_dmadofinan;

{ TPesquisaPonto }

constructor TPesquisaPonto.Create(AOwner: TComponent);
begin
  inherited;
  adocltCad := TadoDataSet.Create(nil);
  adocltCad := DEvolveQuery('SELECT codcad,SALBASE,ADMI,DEMI FROM CLTCAD ',
    dmadofinan.PATH_TRABALHO, '', adocltCad);
  ofolha := TAtualizaFolha_Cliente.Create(self);
  ofolha.diretoriobase := dmadofinan.PATH_BASICO;
  adocltreaj := TadoDataSet.Create(nil);
  ofolha.Gera_Arquivo;
  // para a folha os demitidos não são incluidos
  FIncluiDemitidos := false;
  // adoGratif := TadoDataSet.Create(nil);

end;

destructor TPesquisaPonto.Destroy;
begin
  adocltreaj.Destroy;
  adocltCad.Destroy;
  ofolha.Destroy;
  // adoGratif.Destroy;
  inherited;
end;

function TPesquisaPonto.Domingo_HExtra(thoras, tsal: double): double;
begin
  if thoras = 0 then
    result := 0
  else
  begin
    result := ptRound((thoras * ((tsal / 220) * 2.0)), 2);
  end;
end;

function TPesquisaPonto.Normal_HExtra(thoras, tsal: double): double;
begin
  if thoras = 0 then
    result := 0
  else
    result := ptRound((thoras * ((tsal / 220) * 1.5)), 2);
end;

function TPesquisaPonto.Noturno_HExtra(thoras, tsal: double): double;
begin
  if thoras = 0 then
    result := 0
  else
    result := ptRound((thoras * ((tsal / 220) * 2.25)), 2);
end;

function TPesquisaPonto.PegMeses(data1, data2: Tdate): TList;
var
  ano, mes, dia: word;
  inicio, fim: Tdate;
  objMeses: TobjMeses;
begin
  result := TList.Create;
  inicio := data1; // ENCodeDate(ano,mes,1);

  fim := data2;

  while (data1 <= fim) do
  begin
    if (MonthofTheYear(data1) = MonthofTheYear(data2)) and
      (Yearof(data1) = Yearof(data2)) then
    begin
      objMeses := TobjMeses.Create;
      with objMeses do
      begin
        primeirodia := data1;
        ultimodia := fim;
        anomes := formatDateTime('yyyymm', ultimodia);
      end;
      result.Add(objMeses);
      data1 := fim + 1;
      continue;
    end
    else
    begin
      objMeses := TobjMeses.Create;
      with objMeses do
      begin
        primeirodia := data1;
        ultimodia := UltimoDiaMes(data1);
        anomes := formatDateTime('yyyymm', ultimodia);
      end;
      result.Add(objMeses);

    end;
    data1 := UltimoDiaMes(data1) + 1;

  end;

end;

{ function TPesquisaPonto.salbase(trab, anomes: string; listadata: TList): TobjSalario;
  var
  i: integer;
  dias: double;
  date_pesq: Tdate;
  datapesquisa: string;
  begin
  result := TobjSalario.Create;
  dias := 0;
  for i := 0 to listadata.Count - 1 do
  if (TobjMeses(listadata[i]).anomes = anomes) then
  begin
  dias := DaysinMonth(TobjMeses(listadata[i]).ultimodia);
  datapesquisa := formatDateTime('dd/mm/yyyy', TobjMeses(listadata[i])
  .ultimodia);
  date_pesq := TobjMeses(listadata[i]).ultimodia;
  break;
  end;
  if dias = 0 then
  exit;
  adosalgeral.Filter := '(TRAB = ' + QuotedStr(trab) + ') ' +
  ' and (DATA <= #' + datapesquisa + '#)';
  adosalgeral.SORT := 'DATA DESC';
  adosalgeral.Filtered := true;
  if adosalgeral.RecordCount > 0 then
  begin
  result.salbase := adosalgeral.FieldByName('VALOR').AsFloat;
  result.diareal := ptRound(result.salbase / dias, 4);
  end
  else
  begin
  result.salbase := ofolha.Valor_SalMin(date_pesq);
  result.diareal := ptRound(result.salbase / dias, 4);
  end;
  adosalgeral.Filtered := false;

  end;
}

function TPesquisaPonto.OrganizeAtividade(adoFolhaCalc: TadoDataSet)
  : TadoDataSet;
var
  adoOrganizado: TadoDataSet;
  efetivas: double;
  ok,tnum_mod, tcodser, tsetor, tgleba, tquadra: string;
  vdiarias,vhoras50,vhorasfe,vdias_adc,vhoras100:double;
  ultimadata,inicio,fim: Tdatetime;
  condicaodata : boolean;
begin
  adoOrganizado := TadoDataSet.Create(self);
  adoOrganizado.Clone(adoFolhaCalc);
  adoOrganizado.Recordset := nil;
  adoOrganizado.CreateDataSet;
  adoFolhaCalc.SORT := 'NUM_MOD,CODSER,SETOR,GLEBA,QUADRA,INICIO';
  adoFolhaCalc.First;

  while (not adoFolhaCalc.eof) do
  begin
    tnum_mod := adoFolhaCalc.FieldByName('NUM_MOD').AsString;
    tcodser := adoFolhaCalc.FieldByName('CODSER').AsString;
    tsetor := adoFolhaCalc.FieldByName('SETOR').AsString;
    tgleba := adoFolhaCalc.FieldByName('GLEBA').AsString;
    tquadra := adoFolhaCalc.FieldByName('QUADRA').AsString;
    vdiarias := 0;
    efetivas := 0;
    vhoras50 := 0;
    vhoras100 := 0;
    vhorasfe := 0;
    vdias_adc := 0;
    //ultimadata := adoFolhaCalc.FieldByName('FIM').asDateTime;
    condicaodata := true;
    inicio := adoFolhaCalc.FieldByName('INICIO').asDateTime;
    //ultimadata := inicio;
    fim := adoFolhaCalc.FieldByName('fim').asDateTime;
    ok := adoFolhaCalc.FieldByName('OK').asString;
    while ((tnum_mod + tcodser + tsetor + tgleba +
      tquadra) = (adoFolhaCalc.FieldByName('NUM_MOD').AsString +
      adoFolhaCalc.FieldByName('CODSER').AsString + adoFolhaCalc.FieldByName
      ('SETOR').AsString + adoFolhaCalc.FieldByName('GLEBA').AsString +
      adoFolhaCalc.FieldByName('QUADRA').AsString) )
       and (not adofolhacalc.Eof)
      do
    begin
       { if (fim <> dataVazia)   then
        begin
           if ((adoFolhaCalc.FieldByName('INICIO').asDateTime - fim) > 6)  then
           begin
               break;
            end;
        end;}
        if ((adoFolhaCalc.FieldByName('INICIO').asDateTime - fim) > 6)  then
       begin
           break;
           //condicaodata := false;
           //continue;
       end;
       if (adoFolhaCalc.Fieldbyname('SALARIO').asFloat = 0)  and
          (adoFolhaCalc.Fieldbyname('HORASEXTRA').asFloat = 0) and
          (adoFolhaCalc.Fieldbyname('VDIAS_ADC').asFloat = 0)  then
       begin
          adoFolhaCalc.Next;
          continue;
       end;
       efetivas := efetivas +  adoFolhaCalc.Fieldbyname('EFETIVAS').asFloat;
       vdiarias := vdiarias +  adoFolhaCalc.Fieldbyname('VDIARIAS').asFloat;
       vhoras50 := vhoras50 +  adoFolhaCalc.Fieldbyname('VHORAS50').asFloat;
       vhoras100 := vhoras100 +  adoFolhaCalc.Fieldbyname('VHORAS100N').asFloat;
       vhorasfe := vhorasfe +  adoFolhaCalc.Fieldbyname('VHORASFE').asFloat;
       vdias_adc := vdias_adc +  adoFolhaCalc.Fieldbyname('VDIAS_ADC').asFloat;
       ok := adoFolhaCalc.FieldByName('OK').asString;
       if (fim < adoFolhaCalc.FieldByName('FIM').asDateTime) then
           fim := adoFolhaCalc.FieldByName('FIM').asDateTime;
       adoFolhaCalc.Next;

    end;
    adoOrganizado.Insert;
    adoOrganizado.FieldbyName('SETOR').AsString := tsetor;
    adoOrganizado.FieldbyName('GLEBA').AsString := tgleba;
    adoOrganizado.FieldbyName('QUADRA').AsString := tquadra;
    adoOrganizado.FieldbyName('NUM_MOD').AsString := tnum_mod;
    adoOrganizado.FieldbyName('CODSER').AsString := tcodser;
    adoOrganizado.FieldbyName('INICIO').asDateTime := inicio;
    adoOrganizado.FieldbyName('FIM').asDateTime := fim;
    adoOrganizado.FieldbyName('OK').asString := ok;
    adoOrganizado.FieldbyName('VDIARIAS').AsFloat := vdiarias;
    adoOrganizado.FieldbyName('EFETIVAS').AsFloat := efetivas;
    adoOrganizado.FieldbyName('VHORAS50').AsFloat := vhoras50;
    adoOrganizado.FieldbyName('VHORASFE').AsFloat := vhorasfe;

    adoOrganizado.FieldbyName('VDIAS_ADC').AsFloat := vdias_adc;
    adoOrganizado.FieldbyName('VHORAS100N').AsFloat := vhoras100;
    adoOrganizado.FieldbyName('SALARIO').AsFloat := vdiarias;
    adoOrganizado.FieldbyName('HORASEXTRA').AsFloat := vhoras50+vhorasfe+vhoras100;
    adoOrganizado.FieldbyName('SALBRUTO').AsFloat := vhoras100+vdiarias+adoOrganizado.FieldbyName('HORASEXTRA').AsFloat;

    adoOrganizado.POst;
  end;
result := adoOrganizado;
end;

function TPesquisaPonto.SalariosAtividade(inicio, fim: TDateTime): TadoDataSet;
  procedure CalculeAtividade(adoFolhaCalc, adoFOlhaCapa: TadoDataSet;
    oLista: TList);
  var
    objSalario: TobjSalario;
    efetivas, adcs, diarias, horasfe, horas50: double;
    vadcs, vdiarias, vhorasfe, vhoras50, vadcNoturno: double;
    vadcs_r, vdiarias_r, vhorasfe_r, vhoras50_r, vadcNoturno_r: double;
    noturno: string;
    ttrab, anomes: string;
    i: integer;
    bmark, bmarkmaior: TBytes;
    nometrabalhador, str: string;
  begin
    adoFOlhaCapa.SORT := 'ANOMES,TRAB';
    adoFOlhaCapa.First;
    ttrab := '';
    anomes := '';

    while not adoFOlhaCapa.eof do
    begin
      if (anomes <> adoFOlhaCapa.FieldByName('ANOMES').AsString) then
      begin
        for i := 0 to oLista.Count - 1 do
          if (TobjMeses(oLista[i]).anomes = adoFOlhaCapa.FieldByName('ANOMES')
            .AsString) then
          begin
            break;
          end;
        str := 'SELECT  CLTREAJ.*, cltcad.ult_atual, cltcad.salbase ' +
          ' FROM         REAJUSTE as CLTREAJ, cltcad ' +
          ' WHERE        CLTREAJ.trab = cltcad.codcad AND (CLTREAJ.trab <> '''') AND '
          + ' (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
          + '  (substr(dtos(cltcad.demi), 1, 6) => ''' +
          formatDateTime('yyyymm', TobjMeses(oLista[i]).primeirodia) +
          ''')) and ' + ' (CLTREAJ.data <=  CTOD(''' +
          formatDateTime('mm/dd/yyyy', TobjMeses(oLista[i]).ultimodia) + ''')) '
          + ' ORDER BY CLTREAJ.trab, CLTREAJ.data ';
        adocltreaj := DEvolveQuery(str, dmadofinan.PATH_TRABALHO, '',
          adocltreaj);
        anomes := adoFOlhaCapa.FieldByName('ANOMES').AsString;
      end;

      adoFolhaCalc.Filtered := false;
      adoFolhaCalc.Filter := '(TRAB = ' +
        QuotedStr(adoFOlhaCapa.FieldByName('TRAB').AsString) + ') and ' +
        ' (ANOMES = ' + QuotedStr(adoFOlhaCapa.FieldByName('ANOMES').AsString) +
        ') '; // + ' AND (NOTURNO  = NULL)';
      adoFolhaCalc.Filtered := true;
      adoFolhaCalc.First;
      // caso dos demitidos
      if ( (FIncluiDemitidos = false)and (CLTCAD_Demi(adoFolhaCalc.FieldByName('TRAB').AsString) <> DAtaVazia)
        and (formatDateTime('yyyymm',
        CLTCAD_Demi(adoFolhaCalc.FieldByName('TRAB').AsString)) <=
        adoFolhaCalc.FieldByName('ANOMES').AsString)) then
      begin
        while not adoFolhaCalc.eof do
        begin
          adoFolhaCalc.delete;
        end;
        adoFOlhaCapa.Next;
        continue;
      end;
      objSalario := SalBaseCalc(adoFolhaCalc.FieldByName('TRAB').AsString,
        adoFolhaCalc.FieldByName('ANOMES').AsString, oLista, adocltreaj);
      ttrab := adoFolhaCalc.FieldByName('TRAB').AsString;
      // pega os valores da "capa" do trabalhador e calcula (depois delete esse registro)
      nometrabalhador := CLTCadNome(ttrab);
      adcs := adoFOlhaCapa.FieldByName('DIAS_ADC').AsFloat;
      diarias := adoFOlhaCapa.FieldByName('DIARIAS').AsFloat;
      horasfe := adoFOlhaCapa.FieldByName('HORASFE').AsFloat;
      horas50 := adoFOlhaCapa.FieldByName('HORAS50').AsFloat;
      efetivas := adoFOlhaCapa.FieldByName('EFETIVAS').AsFloat;
      vdiarias := ptRound(((diarias / 8) * objSalario.diareal), 2);
      vhoras50 := 0;
      vhorasfe := 0;
      vadcs := 0;
      vadcNoturno := 0;

      if (adcs <> 0) then
        vadcs := ptRound(((adcs / 8) * objSalario.diareal), 2);
      if (horasfe <> 0) then
        vhorasfe := Domingo_HExtra(horasfe, objSalario.salbase);
      if (horas50 <> 0) then
        vhoras50 := Normal_HExtra(horas50, objSalario.salbase);

      if (adoFolhaCalc.FieldByName('NOTURNO').AsString = 'X') then
      begin
        vadcNoturno := ptRound(((vdiarias + vhorasfe + vhoras50) * 0.25), 2);

      end;
      vadcNoturno_r := vadcNoturno;
      vadcs_r := vadcs;
      vdiarias_r := vdiarias;
      vhorasfe_r := vhorasfe;
      vhoras50_r := vhoras50;

      while (not adoFolhaCalc.eof) do
      begin
        adoFolhaCalc.Edit;
        adoFolhaCalc.FieldByName('NOME').AsString := nometrabalhador;
        adoFolhaCalc.FieldByName('DIAREAL').AsFloat := objSalario.diareal;
        adoFolhaCalc.FieldByName('DIAS').AsFloat :=
          ptRound((adoFolhaCalc.FieldByName('DIARIAS').AsFloat / 8), 3);
        if adoFolhaCalc.FieldByName('DIARIAS').AsFloat <> 0 then
        begin
          adoFolhaCalc.FieldByName('VDIARIAS').AsFloat :=
            ptRound((adoFolhaCalc.FieldByName('DIARIAS').AsFloat / diarias) *
            vdiarias, 2);
          vdiarias_r := vdiarias_r - adoFolhaCalc.FieldByName
            ('VDIARIAS').AsFloat;
        end;
        if (adoFolhaCalc.FieldByName('DIAS_ADC').AsFloat <> 0) then
        begin
          adoFolhaCalc.FieldByName('VDIAS_ADC').AsFloat :=
            ptRound((adoFolhaCalc.FieldByName('DIAS_ADC').AsFloat / adcs) *
            vadcs, 2);
          vadcs_r := vadcs_r - adoFolhaCalc.FieldByName('VDIAS_ADC').AsFloat;
        end;
        if (adoFolhaCalc.FieldByName('HORASFE').AsFloat <> 0) and (horasfe <> 0)
        then
        begin
          adoFolhaCalc.FieldByName('VHORASFE').AsFloat :=
            ptRound((adoFolhaCalc.FieldByName('HORASFE').AsFloat / horasfe) *
            vhorasfe, 2);
          vhorasfe_r := vhorasfe_r - adoFolhaCalc.FieldByName
            ('VHORASFE').AsFloat;
        end;
        if (adoFolhaCalc.FieldByName('HORAS50').AsFloat <> 0) and (horas50 <> 0)
        then
        begin
          adoFolhaCalc.FieldByName('VHORAS50').AsFloat :=
            ptRound((adoFolhaCalc.FieldByName('HORAS50').AsFloat / horas50) *
            vhoras50, 2);
          vhoras50_r := vhoras50_r - adoFolhaCalc.FieldByName
            ('VHORAS50').AsFloat;
        end;
        if (vadcNoturno <> 0) then
        begin
          adoFolhaCalc.FieldByName('VHORAS100N').AsFloat :=
            ptRound(((adoFolhaCalc.FieldByName('VDIARIAS').AsFloat +
            adoFolhaCalc.FieldByName('VHORASFE').AsFloat +
            adoFolhaCalc.FieldByName('VHORAS50').AsFloat) * 0.25), 2);
          vadcNoturno_r := vadcNoturno_r - adoFolhaCalc.FieldByName
            ('VHORAS100N').AsFloat;
        end;

        adoFolhaCalc.FieldByName('SALARIO').AsFloat :=
          adoFolhaCalc.FieldByName('VDIARIAS').AsFloat;
        adoFolhaCalc.FieldByName('HORASEXTRA').AsFloat :=
          adoFolhaCalc.FieldByName('VHORASFE').AsFloat +
          adoFolhaCalc.FieldByName('VHORAS50').AsFloat;

        if (vadcNoturno <> 0) then
        begin
          adoFolhaCalc.FieldByName('HORASEXTRA').AsFloat :=
            adoFolhaCalc.FieldByName('HORASEXTRA').AsFloat +
            adoFolhaCalc.FieldByName('VHORAS100N').AsFloat;
        end;

        adoFolhaCalc.POst;
        adoFolhaCalc.Next;
      end;
      if (vdiarias_r <> 0) then
      begin
        adoFolhaCalc.SORT := 'VDIARIAS DESC';
        adoFolhaCalc.First;
        adoFolhaCalc.Edit;
        adoFolhaCalc.FieldByName('VDIARIAS').AsFloat :=
          adoFolhaCalc.FieldByName('VDIARIAS').AsFloat + vdiarias_r;
        adoFolhaCalc.FieldByName('SALARIO').AsFloat :=
          adoFolhaCalc.FieldByName('SALARIO').AsFloat + vdiarias_r;

        adoFolhaCalc.POst;
      end;
      if (vhoras50_r <> 0) then
      begin
        adoFolhaCalc.SORT := 'VHORAS50 DESC';
        adoFolhaCalc.First;
        adoFolhaCalc.Edit;
        adoFolhaCalc.FieldByName('VHORAS50').AsFloat :=
          adoFolhaCalc.FieldByName('VHORAS50').AsFloat + vhoras50_r;
        adoFolhaCalc.FieldByName('HORASEXTRA').AsFloat :=
          adoFolhaCalc.FieldByName('HORASEXTRA').AsFloat + vhoras50_r;

        adoFolhaCalc.POst;
      end;
      if (vhorasfe_r <> 0) then
      begin
        adoFolhaCalc.SORT := 'VHORASFE DESC';
        adoFolhaCalc.First;
        adoFolhaCalc.Edit;
        adoFolhaCalc.FieldByName('VHORASFE').AsFloat :=
          adoFolhaCalc.FieldByName('VHORASFE').AsFloat + vhorasfe_r;
        adoFolhaCalc.FieldByName('HORASEXTRA').AsFloat :=
          adoFolhaCalc.FieldByName('HORASEXTRA').AsFloat + vhorasfe_r;

        adoFolhaCalc.POst;
      end;
      if (vadcs_r <> 0) then
      begin
        adoFolhaCalc.SORT := 'VDIAS_ADC DESC';
        adoFolhaCalc.First;
        adoFolhaCalc.Edit;
        adoFolhaCalc.FieldByName('VDIAS_ADC').AsFloat :=
          adoFolhaCalc.FieldByName('VDIAS_ADC').AsFloat + vadcs_r;
        adoFolhaCalc.POst;
      end;
      if (vadcNoturno_r <> 0) then
      begin
        adoFolhaCalc.SORT := 'VHORAS100N DESC';
        adoFolhaCalc.First;
        adoFolhaCalc.Edit;
        adoFolhaCalc.FieldByName('VHORAS100N').AsFloat :=
          adoFolhaCalc.FieldByName('VHORAS100N').AsFloat + vadcNoturno_r;
        adoFolhaCalc.FieldByName('HORASEXTRA').AsFloat :=
          adoFolhaCalc.FieldByName('HORASEXTRA').AsFloat + vadcNoturno_r;

        adoFolhaCalc.POst;
      end;

      adoFolhaCalc.SORT := '';
      adoFOlhaCapa.Next;
    end;

    adoFolhaCalc.Filtered := false;
  end;

var
  i, j: integer;
  dias: integer;
  ListaDiasIniciais: TStrings;
  adoFolhaCalc: TadoDataSet;
  objSalario: TobjSalario;
  oLista, ListaQuery: TList;
  adodataset: TadoDataSet;

  str: string;
  oPesqP: TPesquisaPonto;

  adoDAtaSet1: TadoDataSet;
  efetivas, adcs, diarias, horasfe, horas50: double;
  noturno: string;
  ttrab, anomes: string;
  adoFOlhaCapa: TadoDataSet;
begin
  result := nil;
  // é necessário, por hora, pegar cada mes de uma vez...
  // separar os meses dentro do periodo solicitado

  oLista := PegMeses(inicio, fim);
  ListaQuery := TList.Create;

  ListaQuery := TList.Create;
  try
    for i := 0 to oLista.Count - 1 do
    begin
      adodataset := PegPontoAtividades(TobjMeses(oLista[i]).primeirodia,
        TobjMeses(oLista[i]).ultimodia);
      ListaQuery.Add(adodataset);
    end;
  except
    ShowMessage('Erro ao acessar Dados');
    exit;
  end;

  if ListaQuery.Count = 0 then
    exit;

  adoFolhaCalc := TadoDataSet.Create(nil);

  adoFolhaCalc.Clone(TadoDataSet(ListaQuery[0]));
  adoFolhaCalc.Recordset := nil;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'DIARIAS';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'EFETIVAS';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS50';
    DataType := ftBCD;
  end;

  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'HORASFE';
    DataType := ftBCD;
  end;

  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'DiaReal';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'DIAS_ADC';
    DataType := ftBCD;
  end;

  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'DIAS';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VDIARIAS';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VDIAS_ADC';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORASFE';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORAS50';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VDIARIASN';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORASFEN';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORAS50N';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORAS100N';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'SALARIO';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'SALBRUTO';
    DataType := ftBCD;
  end;

  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'HORASEXTRA';
    DataType := ftBCD;
  end;

  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'NOME';
    DataType := ftString;
    size := 45;
  end;




  adoFolhaCalc.CreateDataSet;
  adoFOlhaCapa := TadoDataSet.Create(nil);
  adoFOlhaCapa.Clone(adoFolhaCalc);
  adoFOlhaCapa.Recordset := nil;
  adoFOlhaCapa.CreateDataSet;

  for i := 0 to ListaQuery.Count - 1 do
  begin
    adoDAtaSet1 := TadoDataSet(ListaQuery[i]);
    adcs := 0;
    diarias := 0;
    horasfe := 0;
    horas50 := 0;
    efetivas := 0;
    anomes := adoDAtaSet1.FieldByName('ANOMES').AsString;
    noturno := adoDAtaSet1.FieldByName('NOTURNO').AsString;
    adoDAtaSet1.First;
    while not adoDAtaSet1.eof do
    begin
      ttrab := adoDAtaSet1.FieldByName('TRAB').AsString;
      noturno := adoDAtaSet1.FieldByName('NOTURNO').AsString;
      anomes := adoDAtaSet1.FieldByName('ANOMES').AsString;
      adcs := 0;
      diarias := 0;
      horasfe := 0;
      horas50 := 0;
      efetivas := 0;

      while not adoDAtaSet1.eof and
        (ttrab = adoDAtaSet1.FieldByName('TRAB').AsString) do
      begin
        adoFolhaCalc.Insert;
        for j := 0 to adoDAtaSet1.Fields.Count - 1 do
        begin
          if (adoFolhaCalc.FieldDefs.indexof(adoDAtaSet1.Fields[j]
            .DisplayName) < 0) then
            continue;
          adoFolhaCalc.FieldByName(adoDAtaSet1.Fields[j].DisplayName).value :=
            adoDAtaSet1.FieldByName(adoDAtaSet1.Fields[j].DisplayName).value;
        end;
        adoFolhaCalc.FieldByName('DIAS_ADC').AsFloat :=
          adoDAtaSet1.FieldByName('AD1').AsFloat + adoDAtaSet1.FieldByName
          ('AD2').AsFloat + adoDAtaSet1.FieldByName('AD3').AsFloat +
          adoDAtaSet1.FieldByName('AD4').AsFloat + adoDAtaSet1.FieldByName
          ('AD5').AsFloat + adoDAtaSet1.FieldByName('AD6').AsFloat +
          adoDAtaSet1.FieldByName('AD7').AsFloat;
        adoFolhaCalc.FieldByName('DIARIAS').AsFloat :=
          adoDAtaSet1.FieldByName('D1').AsFloat + adoDAtaSet1.FieldByName('D2')
          .AsFloat + adoDAtaSet1.FieldByName('D3').AsFloat +
          adoDAtaSet1.FieldByName('D4').AsFloat + adoDAtaSet1.FieldByName('D5')
          .AsFloat + adoDAtaSet1.FieldByName('D6').AsFloat +
          adoDAtaSet1.FieldByName('D7').AsFloat;
        adoFolhaCalc.FieldByName('EFETIVAS').AsFloat :=
          adoDAtaSet1.FieldByName('H1').AsFloat + adoDAtaSet1.FieldByName('H2')
          .AsFloat + adoDAtaSet1.FieldByName('H3').AsFloat +
          adoDAtaSet1.FieldByName('H4').AsFloat + adoDAtaSet1.FieldByName('H5')
          .AsFloat + adoDAtaSet1.FieldByName('H6').AsFloat +
          adoDAtaSet1.FieldByName('H7').AsFloat;
        adoFolhaCalc.FieldByName('HORAS50').AsFloat :=
          adoDAtaSet1.FieldByName('HX1').AsFloat + adoDAtaSet1.FieldByName
          ('HX2').AsFloat + adoDAtaSet1.FieldByName('HX3').AsFloat +
          adoDAtaSet1.FieldByName('HX4').AsFloat + adoDAtaSet1.FieldByName
          ('HX5').AsFloat + adoDAtaSet1.FieldByName('HX6').AsFloat +
          adoDAtaSet1.FieldByName('HX7').AsFloat;
        adoFolhaCalc.FieldByName('HORASFE').AsFloat :=
          adoDAtaSet1.FieldByName('FE1').AsFloat + adoDAtaSet1.FieldByName
          ('FE2').AsFloat + adoDAtaSet1.FieldByName('FE3').AsFloat +
          adoDAtaSet1.FieldByName('FE4').AsFloat + adoDAtaSet1.FieldByName
          ('FE5').AsFloat + adoDAtaSet1.FieldByName('FE6').AsFloat +
          adoDAtaSet1.FieldByName('FE7').AsFloat;

        adcs := adcs + adoFolhaCalc.FieldByName('DIAS_ADC').AsFloat;
        diarias := diarias + adoFolhaCalc.FieldByName('DIARIAS').AsFloat;
        horasfe := horasfe + adoFolhaCalc.FieldByName('HORASFE').AsFloat;
        horas50 := horas50 + adoFolhaCalc.FieldByName('HORAS50').AsFloat;
        efetivas := efetivas + adoFolhaCalc.FieldByName('EFETIVAS').AsFloat;
        adoFolhaCalc.POst;
        adoDAtaSet1.Next;
      end;

      adoFOlhaCapa.Insert;
      adoFOlhaCapa.FieldByName('TRAB').AsString := ttrab;
      adoFOlhaCapa.FieldByName('DIAS_ADC').AsFloat := adcs;
      adoFOlhaCapa.FieldByName('DIARIAS').AsFloat := diarias;
      adoFOlhaCapa.FieldByName('HORASFE').AsFloat := horasfe;
      adoFOlhaCapa.FieldByName('HORAS50').AsFloat := horas50;
      adoFOlhaCapa.FieldByName('EFETIVAS').AsFloat := efetivas;
      adoFOlhaCapa.FieldByName('ANOMES').AsString := anomes;
      adoFOlhaCapa.POst;
    end;

  end;

  CalculeAtividade(adoFolhaCalc, adoFOlhaCapa, oLista);

  //
  result := adoFolhaCalc;

end;

function TPesquisaPonto.SalariosTrab(inicio, fim: TDateTime): TadoDataSet;
var
  i, j: integer;
  dias: integer;
  ListaDiasIniciais: TStrings;
  adoFolhaCalc: TadoDataSet;
  objSalario: TobjSalario;
  oLista, ListaQuery: TList;
  adodataset: TadoDataSet;
  ttrab, anomes: string;
  str: string;
  oPesqP: TPesquisaPonto;

  adoDAtaSet1: TadoDataSet;
//  IAsync : IAsyncCall;

begin
  result := nil;
  // é necessário, por hora, pegar cada mes de uma vez...
  // separar os meses dentro do periodo solicitado
  oLista := PegMeses(inicio, fim);
  ListaQuery := TList.Create;

  ListaQuery := TList.Create;
  try


    for i := 0 to oLista.Count - 1 do
    begin
     adodataset := PegCltPontoSalario(TobjMeses(oLista[i]).primeirodia,
       TobjMeses(oLista[i]).ultimodia);
      ListaQuery.Add(adodataset);

    end;
  except
    ShowMessage('Erro ao acessar Dados');
    exit;
  end;

  if ListaQuery.Count = 0 then
    exit;

  adoFolhaCalc := TadoDataSet.Create(nil);

  adoFolhaCalc.Clone(TadoDataSet(ListaQuery[0]));
  adoFolhaCalc.Recordset := nil;
  { with adoFolhaCalc.FieldDefs.AddFieldDef do
    begin
    Name := 'ANOMES';
    DataType := ftString;
    size := 6;
    end;
  }

  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'Salbase';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'DiaReal';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'DIAS_ADC';
    DataType := ftBCD;
  end;

  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'DIAS';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VDIARIAS';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VDIAS_ADC';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORASFE';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORAS50';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VDIARIASN';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORASFEN';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORAS50N';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORAS100N';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'SALARIO';
    DataType := ftBCD;
  end;
  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'HORASEXTRA';
    DataType := ftBCD;
  end;

  with adoFolhaCalc.FieldDefs.AddFieldDef do
  begin
    Name := 'NOME';
    DataType := ftString;
    size := 45;
  end;

  adoFolhaCalc.CreateDataSet;
  for i := 0 to ListaQuery.Count - 1 do
  begin
    adoDAtaSet1 := TadoDataSet(ListaQuery[i]);
    while not adoDAtaSet1.eof do
    begin
      adoFolhaCalc.Insert;
      for j := 0 to adoDAtaSet1.Fields.Count - 1 do
      begin
        if (adoFolhaCalc.FieldDefs.indexof(adoDAtaSet1.Fields[j]
          .DisplayName) < 0) then
          continue;
        adoFolhaCalc.FieldByName(adoDAtaSet1.Fields[j].DisplayName).value :=
          adoDAtaSet1.FieldByName(adoDAtaSet1.Fields[j].DisplayName).value;
      end;
      if i < oLista.Count then
        adoFolhaCalc.FieldByName('ANOMES').AsString :=
          formatDateTime('yyyymm', TobjMeses(oLista[i]).ultimodia);
      adoFolhaCalc.FieldByName('DIAS_ADC').AsFloat :=
        adoDAtaSet1.FieldByName('AD1').AsFloat + adoDAtaSet1.FieldByName('AD2')
        .AsFloat + adoDAtaSet1.FieldByName('AD3').AsFloat +
        adoDAtaSet1.FieldByName('AD4').AsFloat + adoDAtaSet1.FieldByName('AD5')
        .AsFloat + adoDAtaSet1.FieldByName('AD6').AsFloat +
        adoDAtaSet1.FieldByName('AD7').AsFloat;

      adoFolhaCalc.POst;
      adoDAtaSet1.Next;
    end;
  end;

  adoFolhaCalc.SORT := 'ANOMES,TRAB';
  ttrab := '';
  anomes := '';
  while not adoFolhaCalc.eof do
  begin
    if ( (FIncluiDemitidos = false)and (CLTCAD_Demi(adoFolhaCalc.FieldByName('TRAB').AsString) <> DAtaVazia)
      and (formatDateTime('yyyymm', CLTCAD_Demi(adoFolhaCalc.FieldByName('TRAB')
      .AsString)) <= adoFolhaCalc.FieldByName('ANOMES').AsString)) then
    begin
      adoFolhaCalc.delete;
      continue;
    end;
    if (anomes <> adoFolhaCalc.FieldByName('ANOMES').AsString) then
    begin
      for i := 0 to oLista.Count - 1 do
        if (TobjMeses(oLista[i]).anomes = adoFolhaCalc.FieldByName('ANOMES')
          .AsString) then
        begin
          break;
        end;

      str := 'SELECT  CLTREAJ.*, cltcad.ult_atual, cltcad.salbase ' +
        ' FROM         REAJUSTE as CLTREAJ, cltcad ' +
        ' WHERE        CLTREAJ.trab = cltcad.codcad AND (CLTREAJ.trab <> '''') AND '
        + ' (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
        + '  (substr(dtos(cltcad.demi), 1, 6) => ''' + formatDateTime('yyyymm',
        TobjMeses(oLista[i]).primeirodia) + ''')) and ' +
        ' (CLTREAJ.data <=  CTOD(''' + formatDateTime('mm/dd/yyyy',
        TobjMeses(oLista[i]).ultimodia) + ''')) ' +
        ' ORDER BY CLTREAJ.trab, CLTREAJ.data ';
      adocltreaj := DEvolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltreaj);
    end;

    if (ttrab + anomes) <> (adoFolhaCalc.FieldByName('TRAB').AsString +
      adoFolhaCalc.FieldByName('ANOMES').AsString) then
    begin
      objSalario := SalBaseCalc(adoFolhaCalc.FieldByName('TRAB').AsString,
        adoFolhaCalc.FieldByName('ANOMES').AsString, oLista, adocltreaj);
      ttrab := adoFolhaCalc.FieldByName('TRAB').AsString;
      anomes := adoFolhaCalc.FieldByName('ANOMES').AsString;
    end;
    adoFolhaCalc.Edit;
    adoFolhaCalc.FieldByName('NOME').AsString := CLTCadNome(ttrab);
    adoFolhaCalc.FieldByName('SALBASE').AsFloat := objSalario.salbase;
    adoFolhaCalc.FieldByName('DIAREAL').AsFloat := objSalario.diareal;

    adoFolhaCalc.FieldByName('DIAS').AsFloat :=
      ptRound((adoFolhaCalc.FieldByName('DIARIAS').AsFloat / 8), 2);
    if adoFolhaCalc.FieldByName('NOTURNO').AsString <> 'X' then
    begin
      adoFolhaCalc.FieldByName('VDIARIAS').AsFloat :=
        ptRound(((adoFolhaCalc.FieldByName('DIARIAS').AsFloat / 8) *
        objSalario.diareal), 2);
      if (adoFolhaCalc.FieldByName('DIAS_ADC').AsFloat <> 0) then
      begin
        adoFolhaCalc.FieldByName('VDIAS_ADC').AsFloat :=
          ptRound(((adoFolhaCalc.FieldByName('DIAS_ADC').AsFloat / 8) *
          objSalario.diareal), 2);
      end;
      adoFolhaCalc.FieldByName('VHORASFE').AsFloat :=
        Domingo_HExtra(adoFolhaCalc.FieldByName('HORASFE').AsFloat,
        objSalario.salbase);
      adoFolhaCalc.FieldByName('VHORAS50').AsFloat :=
        Normal_HExtra(adoFolhaCalc.FieldByName('HORAS50').AsFloat,
        objSalario.salbase);
      adoFolhaCalc.FieldByName('SALARIO').AsFloat :=
        adoFolhaCalc.FieldByName('VDIARIAS').AsFloat;
      adoFolhaCalc.FieldByName('HORASEXTRA').AsFloat :=
        adoFolhaCalc.FieldByName('VHORASFE').AsFloat + adoFolhaCalc.FieldByName
        ('VHORAS50').AsFloat;
    end
    else
    begin
      adoFolhaCalc.FieldByName('VDIARIASN').AsFloat :=
        ptRound(((adoFolhaCalc.FieldByName('DIARIAS').AsFloat / 8) *
        objSalario.diareal), 2);
      adoFolhaCalc.FieldByName('VHORASFEN').AsFloat :=
        Domingo_HExtra(adoFolhaCalc.FieldByName('HORASFE').AsFloat,
        objSalario.salbase);
      adoFolhaCalc.FieldByName('VHORAS50N').AsFloat :=
        Normal_HExtra(adoFolhaCalc.FieldByName('HORAS50').AsFloat,
        objSalario.salbase);
      adoFolhaCalc.FieldByName('VHORAS100N').AsFloat :=
        ptRound(((adoFolhaCalc.FieldByName('VDIARIASN').AsFloat +
        adoFolhaCalc.FieldByName('VHORASFEN').AsFloat + adoFolhaCalc.FieldByName
        ('VHORAS50N').AsFloat) * 0.25), 2);
      adoFolhaCalc.FieldByName('SALARIO').AsFloat :=
        adoFolhaCalc.FieldByName('VDIARIASN').AsFloat; // +
      adoFolhaCalc.FieldByName('HORASEXTRA').AsFloat :=
        adoFolhaCalc.FieldByName('VHORASFEN').AsFloat + adoFolhaCalc.FieldByName
        ('VHORAS50N').AsFloat + adoFolhaCalc.FieldByName('VHORAS100N').AsFloat;

    end;
    adoFolhaCalc.POst;
    adoFolhaCalc.Next;
  end;

  //
  result := adoFolhaCalc;

end;

function TPesquisaPonto.SalBaseCalc(ttrab: string; anomes: string;
  listadata: TList; adocltreaj: TadoDataSet): TobjSalario;
var
  fator, tperc_reaj: double;
  tsal, tperc_confianca, salmin_calc, residuo: double;
  SalMIn: double;
  dias: double;
  date_pesq: Tdate;
  i: integer;
begin
  result := TobjSalario.Create;
  dias := 0;
  for i := 0 to listadata.Count - 1 do
    if (TobjMeses(listadata[i]).anomes = anomes) then
    begin
      dias := DaysinMonth(TobjMeses(listadata[i]).ultimodia);
      date_pesq := TobjMeses(listadata[i]).ultimodia;
      break;
    end;
  if dias = 0 then
    exit;

  adocltCad.Filter := 'CODCAD = ' + QuotedStr(ttrab);
  adocltCad.Filtered := true;
  if adocltCad.RecordCOunt > 0 then
    fator := adocltCad.FieldByName('SALBASE').AsFloat;

  SalMIn := ofolha.Valor_SalMin(date_pesq);
  // .AsDatetime);
  if fator = 0 then
    fator := 1;
  adocltreaj.Filter := 'TRAB = ' + QuotedStr(ttrab);
  adocltreaj.Filtered := true;

  tperc_confianca := 0;
  salmin_calc := 0;
  residuo := 0;
  while (not adocltreaj.eof) and (adocltreaj.FieldByName('DATA').asDateTime <=
    date_pesq) do
  begin
    tperc_confianca := adocltreaj.FieldByName('PERCCONF').AsFloat;
    if tperc_confianca < 0 then
      tperc_confianca := tperc_confianca * -1;

    tperc_reaj := adocltreaj.FieldByName('REAJ_CALC').AsFloat;
    tperc_reaj := tperc_reaj + tperc_confianca;

    fator := ptRound(fator * (1 + (tperc_reaj / 100)), 4);

    if (adocltreaj.FieldByName('MIN_CALC').AsFloat <> 0) then
      salmin_calc := adocltreaj.FieldByName('MIN_CALC').AsFloat;

    if (adocltreaj.FieldByName('MIN_CALC').AsFloat = 0) and
      (adocltreaj.FieldByName('REAJ_CALC').AsFloat = 0) and
      (adocltreaj.FieldByName('PERCCONF').AsFloat = 0) then
    begin
      salmin_calc := 0;
      residuo := 0;
    end;
    if (adocltreaj.FieldByName('RESIDUO').AsFloat <> 0) then
      residuo := adocltreaj.FieldByName('RESIDUO').AsFloat;

    adocltreaj.Next;
  end;

  if (salmin_calc <> 0) then
    tsal := ptRound(fator * salmin_calc, 2)
  else
    tsal := ptRound(fator * SalMIn, 2);
  tsal := tsal + residuo;

  result.salbase := tsal;
  result.diareal := ptRound(result.salbase / dias, 4);

end;

function TPesquisaPonto.PegCltPontoSalario(inicio, fim: TDateTime): TadoDataSet;
var
  Campo_Mov: TList;
  oPonto: TObjPonto;
  i: integer;
  str: string;
  dias: integer;
  ListaDiasIniciais: TStrings;
  vet_Sabado: TStrings;
  icasesabado, efetivasabado: string;
  // diariastr: string;
  // mesanostr: string;
  anomes: string;
begin

  result := TadoDataSet.Create(nil);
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

  { mesanostr := ' SUBS(DTOS(' +
    ' iif( (c1.FATOR <> null) or (c1.FATOR <> 0),p.DATA,' +
    'iif((c2.FATOR <> null) or (c2.FATOR <> 0),p.DATA+1,' +
    'iif((c3.FATOR <> null) or (c3.FATOR <> 0),p.DATA+2,' +
    'iif((c4.FATOR <> null) or (c4.FATOR <> 0),p.DATA+3,' +
    'iif((c5.FATOR <> null) or (c5.FATOR <> 0),p.DATA+4,' +
    'iif((c6.FATOR <> null) or (c6.FATOR <> 0),p.DATA+5,' +
    'iif((c7.FATOR <> null) or (c7.FATOR <> 0),p.DATA+6,CTOD(''''))))))))),1,6) '; }
  anomes := QuotedStr(formatDateTime('yyyymm', fim));

  // str := 'SELECT ' + mesanostr + ' as anomes, p.trab,p.noturno, ' +
  str := 'SELECT  p.trab,p.noturno, ' + anomes + ' as Anomes ,' +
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

    + ' SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c1.HORAS)  ,0,ROUND((c1.HORAS  * (g.percent / 100) ),3)) as numeric(6,4))) AS AD1, '
    + 'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c2.HORAS) ,0,ROUND((c2.HORAS  * (g.percent / 100) ),3)) as numeric(6,4)) )AS AD2, '
    + 'SUM(CAST(iif(EMPTY(g.codser) or EMPTY(c3.HORAS) ,0,ROUND(((c3.HORAS/ icase('
    + efetivasabado + ')) * ' +
    '(g.percent / 100)),3 ))as numeric(6,4) ))AS AD3, ' +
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
    + ' GROUP BY p.TRAB,p.noturno, anomes ' + ' ORDER BY p.TRAB ';
  // + ' AND (' + mesanostr + ' <> '''' ) ' +
  // ' GROUP BY p.TRAB,anomes,p.noturno ' + ' ORDER BY p.TRAB ';

  try
    result := DEvolveQuery(str, dmadofinan.PATH_TRABALHO, '', result);

  except
    ShowMessage('Erro Pesquisa perido mes');
    result := nil;
  end;

end;

function TPesquisaPonto.PegPontoAtividades(inicio, fim: TDateTime): TadoDataSet;
var
  Campo_Mov: TList;
  oPonto: TObjPonto;
  i: integer;
  str: string;
  dias: integer;
  ListaDiasIniciais: TStrings;
  vet_Sabado: TStrings;
  icasesabado, efetivasabado: string;
  anomes, iniciostr, fimstr: string;
  mindata, maxdata, okdata: string;
  where_datas1, where_datas2: string;
begin

  result := TadoDataSet.Create(nil);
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



  // not ((data = {04/28/2016}) and (DIA4 ='') AND (DIA5='') AND (DIA6='') and (DIA7='')    )
  // not ((data = {04/28/2016}) and (DIA4 ='') AND (DIA5='') AND (DIA6='') and (DIA7='')    )
  // and
  // not ((data = {05/26/2016}) and (DIA1 ='') AND (DIA2='') AND (DIA3='') and (DIA4='') and (DIA5='') and (DIA6='')  )

  anomes := QuotedStr(formatDateTime('yyyymm', fim));

  iniciostr := ' {' + formatDateTime('mm/dd/yyyy', inicio) + '} ';
  fimstr := ' {' + formatDateTime('mm/dd/yyyy', fim) + '} ';

 { mindata := 'MIN(iif((dia1 <> '''') and (data >=' + iniciostr +
    ') ,data,iif((dia2 <> '''') and (data+1 >=' + iniciostr + '),data+1,' +
    'iif((dia3 <> '''') and (data+2 >=' + iniciostr + '),data+2,' +
    'iif((dia4 <> '''' and dia4 <> ''R'' and  (data+3 >=' + iniciostr +
    ') ) ,data+3,' + 'iif(dia5 <> '''' and (data+4 >=' + iniciostr +
    '),data+4,iif(dia6 <> ''''and (data+5 >=' + iniciostr +
    ') ,data+5,iif(dia7 <> '''',data+6,'+ iniciostr +')))))))) as INICIO ';

 { maxdata := 'MAX(iif(dia7 <> '''' and (data+6 <=' + fimstr +
    ') ,data+6,iif(dia6 <> '''' and (data+5 <=' + fimstr + ') ,data+5,' +
    'iif(dia5 <> '''' and (data+4 <=' + fimstr + ') ,data+4,' +
    'iif((dia4 <> '''' and dia4 <> ''R'') and (data+3 <=' + fimstr + '),data+3,'
    + 'iif(dia3 <> '''' and  (data+2 <=' + fimstr +
    ') ,data+2,iif(dia2 <> '''' and (data+1 <=' + fimstr +
    '),data+1,'+fimstr+'))))))) as FIM  ';}


  mindata := ' (iif(((c1.HORAS <> 0) or (c1.HORAS <> NULL)) and (data >=' + iniciostr +
    ') ,data,iif(((c2.HORAS <> 0) or (c2.HORAS <> NULL)) and (data+1 >=' + iniciostr + '),data+1,' +
    'iif(((c3.HORAS <> 0) or (c3.HORAS <> NULL)) and (data+2 >=' + iniciostr + '),data+2,' +
    'iif( ((c4.HORAS <> 0) or (c4.HORAS <> NULL)) and  (data+3 >=' + iniciostr +
    ')  ,data+3,' + 'iif(((c5.HORAS <> 0) or (c5.HORAS <> NULL)) and (data+4 >=' + iniciostr +
    '),data+4,iif(((c6.HORAS <> 0) or (c6.HORAS <> NULL)) and (data+5 >=' + iniciostr +
    ') ,data+5,iif(((c7.HORAS <> 0) or (c7.HORAS <> NULL)),data+6,'+ iniciostr +')))))))) as INICIO ';

{  maxdata := '(iif( (not EMPTY(c7.HORAS)) and (data+6 <=' + fimstr +
    ') ,data+6,iif( (not EMPTY(c6.HORAS)) and (data+5 <=' + fimstr + ') ,data+5,' +
    'iif( (not EMPTY(c5.HORAS)) and (data+4 <=' + fimstr + ') ,data+4,' +
    'iif(( ( not EMPTY(c4.HORAS)) and dia4 <> ''R'') and (data+3 <=' + fimstr + '),data+3,'
    + 'iif( (not EMPTY(c3.HORAS)) and  (data+2 <=' + fimstr +
    ') ,data+2,iif( (not EMPTY(c2.HORAS)) and (data+1 <=' + fimstr +
    '),data+1,data'+
    '))))))) as FIM ';
 }

  maxdata := '(iif( ((c7.HORAS <> 0) or (c7.HORAS <> NULL)) and (data+6 <=' + fimstr +
    ') ,data+6,iif( ((c6.HORAS <> 0) or (c6.HORAS <> NULL))  and (data+5 <=' + fimstr + ') ,data+5,' +
    'iif( ((c5.HORAS <> 0) or (c5.HORAS <> NULL)) and (data+4 <=' + fimstr + ') ,data+4,' +
    'iif( ((c4.HORAS <> 0) or (c4.HORAS <> NULL))  and (data+3 <=' + fimstr + '),data+3,'
    + 'iif( ((c3.HORAS <> 0) or (c3.HORAS <> NULL)) and  (data+2 <=' + fimstr +
    ') ,data+2,iif( ((c2.HORAS <> 0) or (c2.HORAS <> NULL)) and (data+1 <=' + fimstr +
    '),data+1,iif( ((c1.HORAS <> 0) or (c1.HORAS <> NULL)) and (data >=' + iniciostr +
    '),data,'+iniciostr+
    ')))))))) as FIM ';




  str := 'SELECT  p.trab, ' + anomes +
    ' as anomes,p.noturno, p.codser,p.num_mod,p.fazmov as gleba,p.setor,p.bl as quadra,p.OK, '
    + mindata + ',' + maxdata + ',' + ' SUM(p.QUANT) as QUANT,'
  //  + mindata + ',' + ' SUM(p.QUANT) as QUANT,'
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
    result := DEvolveQuery(str, dmadofinan.PATH_TRABALHO, '', result);

  except
    ShowMessage('Erro Pesquisa perido mes');
    result := nil;
  end;

end;




end.


