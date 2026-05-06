unit funcoes_trab_Servidor;

interface

uses
  Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, AdoInt, AdoDb, DB, DBXJSON, funcoes_uti_Servidor, classes_uti,
  ExtCtrls,
  DateUtils,
  System.JSON;
// , funcoes,  DBFuncoes;

type

  TObjPonto = class(TOBJECT)
    semana: TDate;
    inicio_semana: TDate;
    fim_semana: TDate;
    temDomingo: Boolean;
    IndDomingo: integer;
    IndSabado: integer;
    Horas_Padrao: currency;
    NDias: integer;
    DiaInicial: integer;
    DiaFinal: integer;
  end;

  TObjCadast = class(TOBJECT)
    dias_trab: integer;
    tsal: double;
    tdemi: Boolean;
    datademi, dataadmi: TDate;
    ret_demi: Boolean;
    ret_admi: Boolean;
    gleba: string;
    ndepend: integer;
    emferias: Boolean;
    irdepend: integer;
    constructor Create;
    destructor Destroy; override;
  end;

  TobjBookMark = class(TOBJECT)
    bmark: TBytes;
  end;

  TCLTCodigo = Class(TOBJECT)
    INDCod: string;
    DESCCod: string;
    Diarias: currency;
    Horas50: currency;
    Horas100: currency;
    HorasFe: currency;
    DiariasN: double;
    Horas50N: double;
    HorasFeN: double;
    Diarias_ADC: currency;
    GRATIF_ADC: currency;
    Horas_Efetivas: currency;
    Compati: string;
    Quant: double;
  end;

  TDiaCodigo = Class(TOBJECT)
    VetCod: array of string;
    Diarias: currency;
    Horas_Extra: currency;
    DiariasN: currency;
    Horas_ExtraN: currency;

    Diarias_ADC: currency;
    GRATIF_ADC: currency;
  end;

  TCLTGleba = Class(TOBJECT)
    Diarias: double;
    // salario pago adcionalmente
    Diarias_ADC: double;
    GRATIF_ADC: double;
    Horas50: double;
    Horas100: double;
    HorasFe: double;
    DiariasN: double;
    Horas50N: double;
    HorasFeN: double;

    Horas_Efetivas: double;
    Quant: double;
    VlrDiaria: double;
    ok: string;
  end;

  TObjFI = class(TOBJECT)
    FI: integer;
    Doenca: integer;
    FE: integer;
  end;

  TObjTrab = class(TOBJECT)
    Vet3: TList;
    Vet7: TObjFI;
    Vet2: TStrings;
    ret_demi: Boolean;
    ret_admi: Boolean;
    datademi: TDateTime;
    dataadmi: TDateTime;
  end;

  TObjTarefa = class(TOBJECT)
    Centros: TStrings;
    // Registros : TList;
  end;

  TObjRegistro = class(TOBJECT)
    data: TDateTime;
    VALOR: double;
    FAZMOV: string;
    NUM_MOD: string;
    CODSER: string;
    BL: string;
    Tipo: string;
  end;

  TObjCentro = class(TOBJECT)
    Registro: TObjRegistro;
    tot_valor: double;
    Hist: string;
    Tipo: string;
    tot_diarias: double;
    tot_diarias_ADC: double;
    tot_GRATIF_ADC: double;
    tot_horas: double;
    tot_quant: double;
    data: TDateTime;
  end;

  TObjVet3 = class(TOBJECT)
    Dados: TList;
    ponto: string;

  end;

  TObjGleba = class(TOBJECT)
    FAZMOV: string;
    BL: string;
    NUM_MOD: string;
    CODSER: string;
    semana: TList;
    // CodGleba : TCLTGleba;
  end;

  TObjFerias = class(TOBJECT)
    Ferias: Boolean;
    Salcontrib: double;
    INSS: double;
    SALFAM: double;
    Prov_Ferias: double;
    Prov_Decimo: double;
  end;

  // gratificação por atividade especial
  TCLTGratif = Class(TOBJECT)
    NUM_MOD: string;
    CODSER: string;
    setor: string;
    perc_diaria: double;
    vlr_real: double;
    dta_ini: TDateTime;
    dta_fim: TDateTime;
  end;

  TAtualizaFolha = class(TComponent)

    oModelo: TClassModelo;
    oservico: TClassServico;
    oAreas: TClassAreas;
    oSetores: TClassSetores;
    ocaixas: TClassCaixas;
    oplantas: TClassPLantas;

    ListaTRab: TStrings;
    ListaTarefa: TStrings;
    Campo_Mov: TList;
  private
    total_ferias: double; // total da provisão de ferias
    total_decimo: double; // total da provisão de decimo
    total_fgts: double;
    // private
  public
    dircampotrabalho: string;
    direscritorestoque: string;

    adocltfolhageral: TAdoDataSet;
    adoTabSal: TAdoDataSet;
    adoTabInss: TAdoDataSet;
    adoTabSalFam: TAdoDataSet;
    adoTabIRDedu: TAdoDataSet;
    adoTabIR: TAdoDataSet;
    adocltreaj: TAdoDataSet;
    IndTrab, IndTarefa: integer;
    FolhaPack: Boolean;
    ListaCad: TStringList;
    _maxid: longint;
    logErros: TStrings;
  public
    Tipo: string;
    TABCODIGo: TStringList;
    TABGratif: TStringList;
    DatasSemana: TStringList;
    ListaSelecao: TStrings;
    diretoriobase: string;
    inicio, fim, DataDigitada: TDateTime;
    Perc_Adiant: double;
    SalMin, fgts: double;
    NaoGrave: Boolean;
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    function Gera_Arquivo(tdata: TDateTime): TJSONArray;

    function CodificaDatas(tdata: TDateTime): Boolean;
    function Gera_Tarefa: Boolean;
    function Gera_Valores(): Boolean;
    function Atualiza_Tarefa: Boolean;
    function Atualiza_Folha: Boolean;
    function Atualiza_Adiant: Boolean;
    function Enche_TabCodigo: TStringList;
    function Enche_TabGratif: TStringList;

    function ValoresFerias(ttrab: string; fim: TDateTime): TObjFerias;
    function Valor_FGts(salario: double; tdata: TDateTime): double;
    function Vlr_SalMensal(diariaGlobal, tsal: double): TCLTGleba;
    function EsteMEsHoras: TCLTGleba;
    function Domingo_HExtra(thoras, tsal: double): double;
    function Normal_HExtra(thoras, tsal: double): double;
    function Noturno_HExtra(thoras, tsal: double): double;

    function EstaSemanaHoras(n: integer): TCLTGleba;

    function Em_Ferias(tcod: string; tdata: TDateTime): Boolean; // lisacad
    function Grave_Real_Corrente(SalMes, horasMes: TCLTGleba;
      tcentro, tponto: string; tsal, dia_real: double;
      ndias_periodo, dias_trab: integer; objcad: TObjCadast): TList;
    function Preencha_Emp(oRegistro: TObjRegistro; oCentro: TObjCentro): string;
    function COmpacteCLTFolha: Boolean;
    function Peg_Ponto(tdata: TDateTime): TList;
    function Peg_Ponto_LongoPeriodo(tdata, tdata2: TDateTime): TList;

    function TesteAdiantamento(inicio, fim: TDate): Boolean;

    // function Descubra_Salbase(tcod: string; tsalbase: double;
    // tUlt_Atual, tdata2: TDateTime): double; // listacad
    function Valor_SalMin(tdata: TDateTime): double;
    function Valor_TaxaFgts(tdata: TDateTime): double;
    function PegQuantidade(tquadra, tcodser, tnum: string;
      dtaponto, dtafim: TDate): double;
    function Pesquise_Dep(tcod: string; tdata: TDateTime): integer;
    // listacad
    function Pesquise_IRDep(tcod: string; tdata: TDateTime): integer;
    // listacad
    function PesqDeduzIR(tcod: string; tdata: TDateTime): double;
    function Valor_DeduzIR(tdata: TDateTime): double;
    function CalcSalbase(tcod: string; tsalbase: double;
      tadmi, tdata: TDateTime): double;
    function TaxaInss(tdata: TDateTime; tvalor: double): double;
    function Calc_SalFAm(tdata: TDateTime; tvalor: double;
      depend: integer): double;
    function CalcInss(tdata: TDateTime; tvalor: double): double;
    function RetornaListaCad(): Boolean;
    function CalcIRF(tcod: string; tdata: TDateTime;
      tvalor, tinss: double): double;
    // procedure tblMovFinBeforePost(DataSet: TDataSet);
    function FaltasInJustificadas(inicio, fim: TDateTime;
      ttrab: string): integer;
  end;

function DiadoPonto(tdata: TDateTime; tconst: string): TDate;
function DiaFinaldoPonto(tdata: TDateTime; tconst: string): TDate;
function DiadaSemana(tdata: TDateTime): string;

function PegValorDiariaAvulso(ttrab: string; tdata: TDateTime): double;
function VerifiqueAnosIndez(admi, opcao: TDateTime): integer;

// function FaltasInJustificadas(inicio, fim: TDateTime; ttrab: string): integer;
function PegCodigoPOnto(i_Inicio, i_fim: integer;
  tponto, tcodigo: string): integer;
function DireitoFerias_Faltas(nfaltas: integer): integer;
function DtaPagQuinzena(tdata: TDateTime): TDateTime;
function Peg_Ponto_LongoPeriodo(tdata, tdata2: TDateTime): TList;

const

  _DIADASEMANA = 'Quinta';
  _DIAFIMDASEMANA = 'Quarta';

implementation

{
  function TAtualizaFolha.Descubra_Salbase(tcod: string; tsalbase: double;
  tUlt_Atual, tdata2: TDateTime): double;
  var
  str: string;
  adogenerico: TAdoDataSet;
  keyvalues: array of variant;
  // tfiltro:str;
  begin
  adogenerico := TAdoDataSet.Create(self);
  result := tsalbase;
  if result = 0 then
  result := 1;

  str := 'SELECT * FROM CLTREAJ WHERE (TRAB = ''' + tcod +
  ''') order by data';
  adogenerico := AdoQueryLocal(adogenerico, dircampotrabalho, str);
  with adogenerico do
  begin
  if Active = false then
  Active := true;
  First;
  if not eof then
  begin
  if (formatDateTime('yyyymm', tUlt_Atual) < formatDateTime('yyyymm',
  tdata2)) then
  begin
  while not eof and
  (formatDateTime('yyyymm', tdata2) >= formatDateTime('yyyymm',
  FieldbyName('DATA').AsDateTime)) do
  begin
  if not FieldbyName('REAJ').isnull then
  result := ptRound
  (result * (1 + (FieldbyName('REAJ').asFloat / 100)), 4);
  next;
  end;
  end
  else
  begin
  while not eof and
  (formatDateTime('yyyymm', tdata2) >= formatDateTime('yyyymm',
  FieldbyName('DATA').AsDateTime)) do
  next;
  while not eof and (formatDateTime('yyyymm', tUlt_Atual) >=
  formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)) do
  begin
  if not FieldbyName('REAJ').isnull then
  result := ptRound
  (result * (1 + (FieldbyName('REAJ').asFloat / 100)), 4);

  next;
  end;
  end;
  end;
  end;
  adogenerico.Destroy;
  end;
}
// duplicado com calcSalmin

function Peg_Ponto_LongoPeriodo(tdata, tdata2: TDateTime): TList;
var
  ano, mes, dia: word;
  inicio, fim: TDate;
  objPonto: TObjPonto;
  i, ind_semana, j: integer;
begin
  result := TList.Create;
  // DecodeDate(tdata,ano,mes,dia);
  inicio := tdata; // ENCodeDate(ano,mes,1);

  fim := DiaFinaldoPonto(tdata2, _DIAFIMDASEMANA);

  tdata := DiadoPonto(tdata, _DIADASEMANA);

  while (tdata <= fim) do
  begin
    objPonto := TObjPonto.Create;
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

function TAtualizaFolha.Valor_TaxaFgts(tdata: TDateTime): double;
begin
  result := 0;

  with adoTabSal do
  begin
    if Active = false then
      Active := true;
    First;
    while not eof and (formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)
      > formatDateTime('yyyymm', tdata)) do
      next;
    if eof then
      ShowMessage('Informe FGTS')
    else
      result := FieldbyName('FGTS').asFloat;
  end;
  if (result <> 0) and (formatDateTime('yyyymm', tdata) > '200203') then
  begin
    result := ptTruncRound(result, 2);
  end;

end;

function TAtualizaFolha.Valor_SalMin(tdata: TDateTime): double;
begin
  result := 0;
  with adoTabSal do
  begin
    if Active = false then
      Active := true;
    First;
    while not eof and (formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)
      > formatDateTime('yyyymm', tdata)) do
      next;

    if eof then
      ShowMessage('Informe Sal Minimo')
    else
      result := FieldbyName('VALOR').asFloat;
  end;

end;

function DiadoPonto(tdata: TDateTime; tconst: string): TDate;

begin
  result := tdata;
  while (UpperCase(DiadaSemana(result)) <> UpperCase(tconst)) do // Wednesday"
    result := result - 1;
end;

function DiaFinaldoPonto(tdata: TDateTime; tconst: string): TDate;
begin
  result := tdata;
  while (UpperCase(DiadaSemana(result)) <> UpperCase(tconst)) do // Wednesday"
    result := result - 1;
end;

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

function TAtualizaFolha.Peg_Ponto(tdata: TDateTime): TList;
var
  ano, mes, dia: word;
  inicio, fim: TDateTime;
  objPonto: TObjPonto;
  i, ind_semana, j: integer;
  temsabado: Boolean;
begin
  result := TList.Create;
  DecodeDate(tdata, ano, mes, dia);
  inicio := ENCodeDate(ano, mes, 1);
  if Tipo = '' then
    fim := UltimoDiaMes(tdata)
  else if Tipo = 'W' then //
    fim := DiadoPonto(DataDigitada, _DIADASEMANA)
  else
    fim := DiaFinaldoPonto(DataDigitada, _DIAFIMDASEMANA);

  tdata := DiadoPonto(tdata, _DIADASEMANA);

  while (tdata <= fim) do
  begin
    objPonto := TObjPonto.Create;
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
      if fim < fim_semana then
        fim_semana := fim;
      NDias := round(fim_semana - inicio_semana) + 1;
      DiaInicial := (7 - NDias) + 1;
      if ((fim_semana = fim) and (NDias <> 7)) then
        DiaInicial := 1;
      DiaFinal := DiaInicial + NDias - 1;
      temsabado := false;
      IndSabado := 0;
      while ((inicio_semana + IndDomingo) <= fim_semana) and (not temDomingo) do
      begin
        if (DiadaSemana(inicio_semana + IndDomingo) = 'Sabado') and
          (not temsabado) then
        begin
          temsabado := true;
          IndSabado := DiaInicial + IndDomingo;
        end;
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
        begin
          IndDomingo := 0;
          if (temsabado) then
            IndDomingo := DiaInicial + IndDomingo;
        end
        else
          IndDomingo := DiaInicial + IndDomingo;
      end;

      // if (not TemDomingo) then  IndDomingo := 0
      // else
      // IndDomingo := DiaInicial + IndDomingo;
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

function TAtualizaFolha.Peg_Ponto_LongoPeriodo(tdata, tdata2: TDateTime): TList;
var
  ano, mes, dia: word;
  inicio, fim: TDate;
  objPonto: TObjPonto;
  i, ind_semana, j: integer;
begin
  result := TList.Create;
  // DecodeDate(tdata,ano,mes,dia);
  inicio := tdata; // ENCodeDate(ano,mes,1);

  fim := DiaFinaldoPonto(tdata2, _DIAFIMDASEMANA);

  tdata := DiadoPonto(tdata, _DIADASEMANA);

  while (tdata <= fim) do
  begin
    objPonto := TObjPonto.Create;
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
      if fim < fim_semana then
        fim_semana := fim;
      NDias := round(fim_semana - inicio_semana) + 1;
      DiaInicial := (7 - NDias) + 1;
      if ((fim_semana = fim) and (NDias <> 7)) then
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

function TAtualizaFolha.Enche_TabCodigo: TStringList;
var
  oCodigo: TCLTCodigo;
  str: string;
  adogenerico: TAdoDataSet;
begin
  adogenerico := TAdoDataSet.Create(self);
  str := 'SELECT * FROM CLTCODIG';
  adogenerico := AdoQueryLocal(adogenerico, dircampotrabalho, str, '');
  result := TStringList.Create;
  result.Clear;
  TABCODIGo := TStringList.Create;
  TABCODIGo.Clear;

  with adogenerico do
  begin
    if (Active = false) then
      Active := true;
    First;
    while not eof do
    begin
      if FieldbyName('INDCOD').isnull then
      begin
        next;
        continue;
      end;
      oCodigo := TCLTCodigo.Create;
      oCodigo.DESCCod := FieldbyName('DESCCOD').asString;
      oCodigo.INDCod := FieldbyName('INDCOD').asString;
      oCodigo.Diarias := FieldbyName('FATOR').asCurrency;
      // 3  horas normais
      oCodigo.Horas_Efetivas := FieldbyName('HORAS').asCurrency;
      // 4 horas efetivas
      oCodigo.Horas50 := FieldbyName('X_HORAS').asCurrency; // 5 horas 50
      oCodigo.Horas100 := FieldbyName('NOTURNO').asCurrency; // 6  horas 100
      oCodigo.Compati := FieldbyName('COMPATI').asString; // 7
      oCodigo.HorasFe := FieldbyName('H_NORMAL').asCurrency;
      // 8 horas Feriado
      // entrar com salario adcional

      result.AddObject(FieldbyName('INDCOD').asString, oCodigo);
      TABCODIGo.AddObject(FieldbyName('INDCOD').asString, oCodigo);
      next;
    end;
    // active := false;
  end;
  adogenerico.Destroy;

end;

function TAtualizaFolha.Enche_TabGratif: TStringList;
var
  oCodigo: TCLTGratif;
  tsetor, str: string;
  adogenerico: TAdoDataSet;
begin
  adogenerico := TAdoDataSet.Create(self);

  result := TStringList.Create;
  result.Clear;

  str := 'SELECT * FROM GRATIF WHERE ' + '(DTA_INI <= CTOD(''' +
    formatDateTime('mm/dd/yyyy', inicio) + ''') ) AND ' + '( (DTA_FIM > CTOD('''
    + formatDateTime('mm/dd/yyyy', fim) + ''') ) or  ' +
    '( ALLTRIM(DTOS(DTA_FIM)) = '''' ) ) ';
  adogenerico := AdoQueryLocal(adogenerico, dircampotrabalho, str, '');

  try
    with adogenerico do
    begin
      if (Active = false) then
        Active := true;
      First;
      while not eof do
      begin
        if FieldbyName('CODSER').isnull then
        begin
          next;
          continue;
        end;
        if FieldbyName('PERCENT').isnull then
        begin
          next;
          continue;
        end;
        if FieldbyName('VLRDIARIA').isnull then
        begin
          next;
          continue;
        end;
        oCodigo := TCLTGratif.Create;
        oCodigo.NUM_MOD := FieldbyName('NUM_MOD').asString;
        oCodigo.CODSER := FieldbyName('CODSER').asString;
        oCodigo.setor := FieldbyName('SETOR').asString;
        oCodigo.perc_diaria := FieldbyName('PERCENT').asCurrency;
        // 4 horas efetivas
        oCodigo.vlr_real := FieldbyName('VLRDIARIA').asCurrency;
        // 5 horas 50
        oCodigo.dta_ini := FieldbyName('DTA_INI').AsDateTime;
        oCodigo.dta_fim := FieldbyName('DTA_FIM').AsDateTime;
        tsetor := FieldbyName('SETOR').asString;
        if tsetor = '' then
          tsetor := '  ';
        result.AddObject(tsetor + FieldbyName('CODSER').asString, oCodigo);
        next;
      end;
      // active := false;
      Destroy;
    end;
  except
    raise;
  end;

end;

constructor TAtualizaFolha.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  NaoGrave := false;
  Tipo := '';
  SalMin := 0;
  fgts := 0;
  TABCODIGo := nil;
  TABGratif := nil;
  ListaTRab := TStringList.Create;
  ListaTarefa := TStringList.Create;
  IndTrab := -1;
  IndTarefa := -1;
  Campo_Mov := nil;
  Perc_Adiant := 40; // percentual do adiantamento
  oModelo := TClassModelo.Create(self);
  oservico := TClassServico.Create(self);
  adocltfolhageral := TAdoDataSet.Create(self);
  // AdoGenerico := TAdoDataSet.Create(self);
  adoTabSal := TAdoDataSet.Create(self);
  adoTabInss := TAdoDataSet.Create(self);
  adoTabIR := TAdoDataSet.Create(self);
  adoTabIRDedu := TAdoDataSet.Create(self);
  adoTabSalFam := TAdoDataSet.Create(self);
  adocltreaj := TAdoDataSet.Create(self);

  oAreas := TClassAreas.Create(self);
  oSetores := TClassSetores.Create(self);
  ocaixas := TClassCaixas.Create(self);
  oplantas := TClassPLantas.Create(self);
  ListaSelecao := TStringList.Create;
end;

destructor TAtualizaFolha.Destroy;
begin
  if TABCODIGo <> nil then
    TABCODIGo.Destroy;
  if TABGratif <> nil then
    TABGratif.Destroy;
  if ListaCad <> nil then
    ListaCad.Destroy;

  if Campo_Mov <> nil then
    Campo_Mov.Destroy;
  ListaTRab.Destroy;
  ListaTarefa.Destroy;
  oModelo.Destroy;
  oservico.Destroy;
  oAreas.Destroy;
  oSetores.Destroy;
  ocaixas.Destroy;
  oplantas.Destroy;
  adocltfolhageral.Destroy;
  // AdoGenerico.Destroy;
  adoTabSal.Destroy;
  adoTabInss.Destroy;
  adoTabIR.Destroy;
  adoTabIRDedu.Destroy;
  adoTabSalFam.Destroy;
  adocltreaj.Destroy;
  ListaSelecao.Destroy;
  inherited;
end;

function TAtualizaFolha.Gera_Arquivo(tdata: TDateTime): TJSONArray;
var
  ListaCodigo: TStrings;
  // arraycodigos : TJsonArray;
  // otimer :TTimer;
  i: integer;
  // oPonto : TObjPonto;
  // str : string;

begin
  try
    result := TJSONArray.Create;
    logErros := TStringList.Create;

    _maxid := 0;
    direscritorestoque := diretoriobase + '\DADOS';
    dircampotrabalho := diretoriobase + '\DADOS';

    oSetores.diretoriobase := dircampotrabalho;
    ocaixas.diretoriobase := dircampotrabalho;
    oplantas.diretoriobase := dircampotrabalho;

    // result.Add('Antes de Codifica Datas:'+dircampotrabalho);
    adoTabSal := AdoQueryLocal(adoTabSal, dircampotrabalho,
      'SELECT  data, valor, fgts FROM TABSAL WHERE (valor <> 0) ORDER BY DATA DESC');
    adoTabInss := AdoQueryLocal(adoTabInss, dircampotrabalho,
      'SELECT data, faixa, valor1, valor2, taxa FROM TABINSS  ORDER BY DATA DESC,faixa ');
    adoTabIR := AdoQueryLocal(adoTabIR, dircampotrabalho,
      'SELECT  data, faixa, base1, base2, aliq, deduzir FROM TABIR  ORDER BY DATA DESC,faixa');
    adoTabIRDedu := AdoQueryLocal(adoTabIRDedu, dircampotrabalho,
      'SELECT data, deducao FROM IRDEDU ORDER BY DATA DESC');
    adoTabSalFam := AdoQueryLocal(adoTabSalFam, dircampotrabalho,
      'SELECT data, faixa, valor1, valor2, salfam FROM SALFAM ORDER BY DATA DESC,faixa');
    CodificaDatas(DataDigitada);

    SalMin := Valor_SalMin(fim);
    fgts := Valor_TaxaFgts(fim);
    ListaCad := TStringList.Create;
    // result.Add('Antes de RetornaLista Cad:'+dircampotrabalho);
    RetornaListaCad();
    // result.Add('Passei de Retorna ListaCad:'+dircampotrabalho);
    FolhaPack := false;

    Campo_Mov := Peg_Ponto(inicio);

    Enche_TabCodigo;
    TABGratif := Enche_TabGratif;

    Gera_Tarefa;

    Atualiza_Tarefa;

    Gera_Valores();

    // result.Add('Passei Gera_valores');
    if Tipo = '' then
    begin
      try
        Atualiza_Folha;
        result.add('Sucesso Atualização');
      except
        result.add('Erro ao Atualizar Folha');
        exit;
      end;
    end
    else if Tipo = 'A' then // adiantamento
    begin
      try
        Atualiza_Adiant;
        result.add('Sucesso Atualização');
      except
        result.add('Erro ao Atualizar Adiant');
        exit;
      end;
    end;
  except
    result.add('Erro De Exceçaõ Geral');
    exit;

    // raise;
    // ShowMessage('Erro ao Atualizar');
  end;

end;

{ TODO : Verificar a quest~~ao do falseo ponto para MLSA }
function TAtualizaFolha.Gera_Valores(): Boolean;
const
  _TIPOMOV = 'D';
var
  i, j, z, ind_gleba, ind_tab, w, n: integer;
  bmark: TBookMark;
  tindexName: string;
  tactive: Boolean;
  oTrab: TObjTrab;
  oVet3: TObjVet3;
  oGleba: TObjGleba;
  desconta_remun: Boolean;
  ovet_b11: TCLTCodigo;
  oPonto: TObjPonto;
  oCodigo: TCLTCodigo;
  campo: string;
  vet_Sabado: TStrings;
  DiaCodigo: TDiaCodigo;
  tret, tret2: Boolean;
  CodGleba: TCLTGleba;
  indgratif: integer;
  oGratifica: TCLTGratif;
  adocltpontogeral: TAdoDataSet;
  str, tfiltro: string;
  adocltponto: TAdoDataSet;
  ano, mes, dia: word;
  indcad: integer;
  strselecao: string;
  teste: string;
begin

  strselecao := '';
  for i := 0 to ListaSelecao.Count - 1 do
  begin
    strselecao := strselecao + ' (TRAB = ''' + ListaSelecao[i] + ''') ';
    if i < (ListaSelecao.Count - 1) then
      strselecao := strselecao + ' OR ';

  end;
  if (strselecao <> '') then
    strselecao := ' AND ( ' + strselecao + ' ) ';

  adocltponto := TAdoDataSet.Create(self);
  ListaTRab.Clear;

  vet_Sabado := TStringList.Create;
  for i := 1 to 4 do
    vet_Sabado.add(' ' + inttostr(i));
  for i := 1 to 9 do
    vet_Sabado.add('.' + inttostr(i));
  for i := 1 to 4 do
    vet_Sabado.add('C' + inttostr(i));

  oGratifica := nil;

  for i := 0 to Campo_Mov.Count - 1 do
  begin

    oPonto := TObjPonto(Campo_Mov[i]);

    try
      str := 'SELECT * FROM CLTPONTO WHERE  (TIPOMOV = ''' + _TIPOMOV +
        ''') AND ' + ' (DATA >= CTOD(''' + formatDateTime('mm/dd/yyyy',
        TObjPonto(Campo_Mov[i]).semana - 1) + ''')) AND ' + ' (DATA <= CTOD('''
        + formatDateTime('mm/dd/yyyy', TObjPonto(Campo_Mov[i]).semana + 1) +
        ''')) ' + strselecao + ' ORDER BY TRAB';
      adocltponto := AdoQueryLocal(adocltponto, dircampotrabalho, str);
      if adocltponto.Active = false then
        adocltponto.Active := true;
      adocltponto.First;

    except
      raise;
    end;
    oTrab := nil;

    with adocltponto do
    begin
      while (not eof) do
      begin
        if (Tipo = 'A') and false then
        begin
          next;
          oTrab := nil;
          continue;
        end;
        // Inicializa Dados do ponto Individualizado do TRabalhador
        IndTrab := ListaTRab.IndexOf(FieldbyName('TRAB').asString);
        if IndTrab = -1 then
        begin
          oTrab := TObjTrab.Create;
          with oTrab do
          begin
            Vet2 := TStringList.Create;
            Vet7 := TObjFI.Create;
            Vet3 := TList.Create;
            Vet7.FI := 0;
            Vet7.FE := 0;
            Vet7.Doenca := 0;
            indcad := ListaCad.IndexOf(FieldbyName('TRAB').asString);
            if (indcad <> -1) then
            begin
              ret_demi := TObjCadast(ListaCad.Objects[indcad]).ret_demi;
              ret_admi := TObjCadast(ListaCad.Objects[indcad]).ret_admi;
              datademi := TObjCadast(ListaCad.Objects[indcad]).datademi;
              dataadmi := TObjCadast(ListaCad.Objects[indcad]).dataadmi;
            end;
          end;
          for j := 0 to Campo_Mov.Count - 1 do
          begin
            oVet3 := TObjVet3.Create;
            oVet3.ponto := '';
            oVet3.Dados := TList.Create;
            for z := 0 to (7 - 1) do
            begin
              DiaCodigo := TDiaCodigo.Create;
              with DiaCodigo do
              begin
                SetLength(VetCod, 1);
                VetCod[0] := '  ';
                Diarias := 0;
                Horas_Extra := 0;
                Diarias_ADC := 0;
                GRATIF_ADC := 0;
              end;
              oVet3.Dados.add(DiaCodigo);
            end;
            oTrab.Vet3.add(oVet3);

          end;
          ListaTRab.AddObject(FieldbyName('TRAB').asString, oTrab);
          IndTrab := ListaTRab.IndexOf(FieldbyName('TRAB').asString);
        end
        else
          oTrab := TObjTrab(ListaTRab.Objects[IndTrab]);

        desconta_remun := true;
        oVet3 := oTrab.Vet3[i];

        while (not eof) and (FieldbyName('TRAB').asString = ListaTRab.Strings
          [IndTrab]) do
        begin

          if FieldbyName('TIPOMOV').asString = 'D' then
          begin
            if (FieldbyName('FAZMOV').isnull and FieldbyName('BL').isnull and
              FieldbyName('NUM_MOD').isnull and FieldbyName('CODSER').isnull and
              FieldbyName('DIA1').isnull and FieldbyName('DIA2').isnull and
              FieldbyName('DIA3').isnull and FieldbyName('DIA4').isnull and
              FieldbyName('DIA5').isnull and FieldbyName('DIA6').isnull and
              FieldbyName('DIA6').isnull) then
            begin
              next;
              continue;
            end;

            ind_gleba := oTrab.Vet2.IndexOf(FieldbyName('FAZMOV').asString +
              FieldbyName('BL').asString + FieldbyName('NUM_MOD').asString +
              FieldbyName('CODSER').asString);

            if (ind_gleba = -1) then
            begin
              oGleba := TObjGleba.Create;
              oGleba.FAZMOV := FieldbyName('FAZMOV').asString;
              oGleba.BL := FieldbyName('BL').asString;
              oGleba.NUM_MOD := FieldbyName('NUM_MOD').asString;
              oGleba.CODSER := FieldbyName('CODSER').asString;
              oGleba.semana := TList.Create;

              for j := 0 to Campo_Mov.Count - 1 do
              begin
                CodGleba := TCLTGleba.Create;
                with CodGleba do
                begin
                  Diarias := 0;
                  Diarias_ADC := 0;
                  GRATIF_ADC := 0;
                  Horas50 := 0;
                  Horas100 := 0;
                  HorasFe := 0;
                  DiariasN := 0;
                  Horas50N := 0;
                  HorasFeN := 0;
                  Horas_Efetivas := 0;
                  VlrDiaria := 0;
                  Quant := 0;
                  ok := '';
                end;
                oGleba.semana.add(CodGleba);
              end;
              oTrab.Vet2.AddObject(FieldbyName('FAZMOV').asString +
                FieldbyName('BL').asString + FieldbyName('NUM_MOD').asString +
                FieldbyName('CODSER').asString, oGleba);

              ind_gleba := oTrab.Vet2.IndexOf(FieldbyName('FAZMOV').asString +
                FieldbyName('BL').asString + FieldbyName('NUM_MOD').asString +
                FieldbyName('CODSER').asString);
            end
            else
              oGleba := TObjGleba(oTrab.Vet2.Objects[ind_gleba]);

            CodGleba := oGleba.semana[i];

            if not FieldbyName('QUANT').isnull then
              CodGleba.Quant := CodGleba.Quant + FieldbyName('QUANT').asFloat;
            if not FieldbyName('OK').isnull then
            begin // alterei aqui em junho de 2011
              if FieldbyName('QUANT').isnull then
                CodGleba.Quant := CodGleba.Quant +
                  PegQuantidade(FieldbyName('BL').asString,
                  FieldbyName('CODSER').asString, FieldbyName('NUM_MOD')
                  .asString, oPonto.semana, oPonto.semana);
              CodGleba.ok := 'X';
            end;
            indgratif := TABGratif.IndexOf(FieldbyName('SETOR').asString +
              FieldbyName('CODSER').asString);
            if (indgratif = -1) then
              indgratif := TABGratif.IndexOf('  ' + FieldbyName('CODSER')
                .asString);
            if (indgratif <> -1) then
            begin
              oGratifica := TCLTGratif(TABGratif.Objects[indgratif]);
              if ((oGratifica.perc_diaria = 0) and (oGratifica.vlr_real > 0) and
                (FieldbyName('QUANT').asFloat > 0)) then
              begin
                CodGleba.GRATIF_ADC := CodGleba.GRATIF_ADC +
                  (FieldbyName('QUANT').asFloat * oGratifica.vlr_real);
                DiaCodigo := oVet3.Dados[oPonto.DiaInicial - 1];
                DiaCodigo.GRATIF_ADC := DiaCodigo.GRATIF_ADC +
                  ptRound((FieldbyName('QUANT').asFloat *
                  oGratifica.vlr_real), 2);
                oVet3.Dados[oPonto.DiaInicial - 1] := DiaCodigo;
                indgratif := -1;
              end;
            end;
            for j := oPonto.DiaInicial to oPonto.DiaFinal do
            begin
              if (oTrab.ret_demi or oTrab.ret_admi) then
              begin
                if oTrab.ret_demi and
                  ((oPonto.semana + (j - 1)) > oTrab.datademi) then
                  continue;
                if oTrab.ret_admi and
                  ((oPonto.semana + (j - 1)) < oTrab.dataadmi) then
                  continue;
              end;
              campo := 'DIA' + trim(inttostr(j));
              if trim(FieldbyName(campo).asString) = '' then
                continue;
              ind_tab := TABCODIGo.IndexOf(FieldbyName(campo).asString);
              if ind_tab = -1 then
              begin
                // ShowMessage('Tabela de Codigo Incoerente :' + FieldbyName(campo)
                // .asString);
                continue;
              end;
              oCodigo := TCLTCodigo(TABCODIGo.Objects[ind_tab]);

              DiaCodigo := oVet3.Dados[j - 1];
              if (oCodigo.Horas50 = 0) and (oCodigo.Horas100 = 0) THEN
                with DiaCodigo do
                begin
                  tret := false;
                  for z := Low(VetCod) to High(VetCod) do
                  begin
                    if VetCod[z] = '  ' then
                    begin
                      VetCod[z] := oCodigo.INDCod;
                      tret := true;
                      break;
                    end;
                  end;
                  if tret = false then
                  begin
                    SetLength(VetCod, High(VetCod) + 2);
                    VetCod[High(VetCod)] := oCodigo.INDCod;
                  end;
                end;

              if oCodigo.INDCod = 'FI' then
              begin
                oTrab.Vet7.FI := oTrab.Vet7.FI + 1;
                desconta_remun := true;

              end;
              if trim(oCodigo.INDCod) = 'A' then
              begin

                oTrab.Vet7.Doenca := oTrab.Vet7.Doenca + 1;

              end;
              if oCodigo.INDCod = 'FE' then
              begin
                oTrab.Vet7.FE := oTrab.Vet7.FE + 1;
                if (oPonto.temDomingo) and (j = oPonto.IndDomingo) then
                  desconta_remun := true;

              end;

              // horario normal
              oCodigo.Diarias := ptRound(oCodigo.Diarias, 4);

              if oCodigo.Diarias > 0 then
              begin

                if (fim < strtodate('01/01/2012')) then
                begin

                  if (oPonto.IndDomingo = j) and (oCodigo.Horas_Efetivas > 0)
                  then
                  begin
                    CodGleba.HorasFe := CodGleba.HorasFe + oCodigo.Diarias;
                    DiaCodigo.Horas_Extra := DiaCodigo.Horas_Extra +
                      oCodigo.Diarias;
                    if (FieldbyName('NOTURNO').asString = 'X') then
                    begin
                      CodGleba.HorasFeN := CodGleba.HorasFeN + oCodigo.Diarias;
                      DiaCodigo.Horas_ExtraN := DiaCodigo.Horas_ExtraN +
                        oCodigo.Diarias;
                    end;
                  end
                  else // caso de sabado
                    if (oPonto.IndSabado = j) and
                      (vet_Sabado.IndexOf(oCodigo.INDCod) <> -1) then
                    begin
                      CodGleba.Diarias := CodGleba.Diarias +
                        (oCodigo.Diarias * 2);
                      DiaCodigo.Diarias := DiaCodigo.Diarias +
                        (oCodigo.Diarias * 2);
                      if (FieldbyName('NOTURNO').asString = 'X') then
                      begin
                        CodGleba.DiariasN := CodGleba.DiariasN +
                          (oCodigo.Diarias * 2);
                        DiaCodigo.DiariasN := DiaCodigo.DiariasN +
                          (oCodigo.Diarias * 2);

                      end;
                    end
                    else
                    begin
                      CodGleba.Diarias := CodGleba.Diarias + oCodigo.Diarias;
                      DiaCodigo.Diarias := DiaCodigo.Diarias + oCodigo.Diarias;
                      if (FieldbyName('NOTURNO').asString = 'X') then
                      begin
                        CodGleba.DiariasN := CodGleba.DiariasN +
                          oCodigo.Diarias;
                        DiaCodigo.DiariasN := DiaCodigo.DiariasN +
                          oCodigo.Diarias;
                      end;
                    end;
                end
                else
                begin

                  if (oPonto.IndSabado = j) and
                    (vet_Sabado.IndexOf(oCodigo.INDCod) <> -1) then
                  begin
                    CodGleba.Diarias := CodGleba.Diarias +
                      (oCodigo.Diarias * 2);
                    DiaCodigo.Diarias := DiaCodigo.Diarias +
                      (oCodigo.Diarias * 2);
                    if (FieldbyName('NOTURNO').asString = 'X') then
                    begin
                      CodGleba.DiariasN := CodGleba.DiariasN +
                        (oCodigo.Diarias * 2);
                      DiaCodigo.DiariasN := DiaCodigo.DiariasN +
                        (oCodigo.Diarias * 2);

                    end;
                  end
                  else
                  begin
                    CodGleba.Diarias := CodGleba.Diarias + oCodigo.Diarias;
                    DiaCodigo.Diarias := DiaCodigo.Diarias + oCodigo.Diarias;
                    if (FieldbyName('NOTURNO').asString = 'X') then
                    begin
                      CodGleba.DiariasN := CodGleba.DiariasN + oCodigo.Diarias;
                      DiaCodigo.DiariasN := DiaCodigo.DiariasN +
                        oCodigo.Diarias;
                    end;
                  end;
                end;
              end;
              if oCodigo.HorasFe > 0 then
              begin
                CodGleba.HorasFe := CodGleba.HorasFe + oCodigo.HorasFe;
                DiaCodigo.Horas_Extra := DiaCodigo.Horas_Extra +
                  oCodigo.HorasFe;
                if (trim(FieldbyName('NOTURNO').asString) = 'X') then
                begin
                  CodGleba.HorasFeN := CodGleba.HorasFeN + oCodigo.HorasFe;
                  DiaCodigo.Horas_ExtraN := DiaCodigo.Horas_ExtraN +
                    oCodigo.HorasFe;

                end;
              end;

              if oCodigo.Horas50 > 0 then
              begin
                CodGleba.Horas50 := CodGleba.Horas50 + oCodigo.Horas50;
                if (trim(FieldbyName('NOTURNO').asString) = 'X') then
                begin
                  CodGleba.Horas50N := CodGleba.Horas50N + oCodigo.Horas50;
                end;
                // DiaCodigo.Horas_Extra := DiaCodigo.Horas_Extra + oCodigo.Horas50;
              end;
              if (fim < strtodate('01/01/2012')) then
              begin

                if oCodigo.Horas100 > 0 then
                begin
                  CodGleba.Horas100 := CodGleba.Horas100 + oCodigo.Horas100;

                  // DiaCodigo.Horas_extra := DiaCodigo.Horas_Extra + oCodigo.Horas100;
                end;
              end;
              // HORAS EFETIVAMENTE TRABALHADAS

              if oCodigo.Horas_Efetivas > 0 then
              begin
                if (oPonto.IndSabado = j) and (trim(oCodigo.INDCod) = 'X') then
                begin
                  CodGleba.Horas_Efetivas := CodGleba.Horas_Efetivas +
                    (oCodigo.Horas_Efetivas / 2);
                  if (indgratif > -1) then
                  begin
                    CodGleba.Diarias_ADC := CodGleba.Diarias_ADC +
                      ((oCodigo.Horas_Efetivas / 2) *
                      (oGratifica.perc_diaria / 100));
                    DiaCodigo.Diarias_ADC := DiaCodigo.Diarias_ADC +
                      ((oCodigo.Horas_Efetivas / 2) *
                      (oGratifica.perc_diaria / 100));
                  end;
                end
                else
                begin
                  if (indgratif > -1) then
                  begin
                    CodGleba.Diarias_ADC := CodGleba.Diarias_ADC +
                      (oCodigo.Horas_Efetivas * (oGratifica.perc_diaria / 100));
                    DiaCodigo.Diarias_ADC := DiaCodigo.Diarias_ADC +
                      (oCodigo.Horas_Efetivas * (oGratifica.perc_diaria / 100));
                  end;
                  CodGleba.Horas_Efetivas := CodGleba.Horas_Efetivas +
                    oCodigo.Horas_Efetivas;
                end;
              end;

              // gratificação por lançamento simples  (quantidade informada x preço)
              { if (indgratif > -1) then
                begin
                if ((ogratifica.perc_diaria = 0) and (ogratifica.vlr_real > 0) and (FieldbyName('QUANT').asFloat > 0) ) then
                begin
                CodGLeba.Diarias_ADC := CodGLeba.Diarias_ADC   + ( FieldbyName('QUANT').asFloat * ogratifica.vlr_real );
                DiaCodigo.Diarias_ADC := DiaCodigo.Diarias_ADC + ( FieldbyName('QUANT').asFloat * ogratifica.vlr_real );
                end;
                end;
              }
              oVet3.Dados[j - 1] := DiaCodigo;
            end;

            oGleba.semana[i] := CodGleba;
            oTrab.Vet2.Objects[ind_gleba] := TObjGleba(oGleba);

          end;
          next;
        end;
        if oTrab <> nil then
        begin
          oTrab.Vet3[i] := oVet3;
          ListaTRab.Objects[IndTrab] := oTrab;
        end;
      end;
    end;

  end;

  for i := 0 to (ListaTRab.Count - 1) do
  begin
    IndTrab := i;
    oTrab := TObjTrab(ListaTRab.Objects[IndTrab]);
    for n := 0 to Campo_Mov.Count - 1 do
    begin
      oPonto := TObjPonto(Campo_Mov[n]);
      oVet3 := TObjVet3(oTrab.Vet3[n]);
      oVet3.ponto := '';

      for j := oPonto.DiaInicial to oPonto.DiaFinal do
      begin
        if (oTrab.ret_demi or oTrab.ret_admi) then
        begin
          if oTrab.ret_demi and ((oPonto.semana + (j - 1)) > oTrab.datademi)
          then
            continue;
          if oTrab.ret_admi and ((oPonto.semana + (j - 1)) < oTrab.dataadmi)
          then
          begin
            oVet3.ponto := oVet3.ponto + '  ';
            continue;
          end;
        end;
        DiaCodigo := oVet3.Dados[j - 1];
        with DiaCodigo do
        begin
          if High(VetCod) = 0 then
            oVet3.ponto := oVet3.ponto + completeDireita(VetCod[0], 2)
          else if Diarias <> 0 then
          begin
            if (Diarias >= 7.9) and (Diarias <= 8.1) then
            begin
              tret := false;
              tret2 := false;

              for z := Low(VetCod) to High(VetCod) do
                if (copy(VetCod[z], 1, 1) = 'Y') then
                begin
                  tret2 := true;
                  break;
                end;
              if tret2 then
              begin
                oVet3.ponto := oVet3.ponto + 'Y6'
              end
              else
              begin
                for z := Low(VetCod) to High(VetCod) do
                  if completeDireita(VetCod[z], 2) = 'R ' then
                  begin
                    tret := true;
                    break;
                  end;
                if not tret then
                  oVet3.ponto := oVet3.ponto + 'X '
                else
                  oVet3.ponto := oVet3.ponto + 'R ';
              end;
            end
            else
            begin
              tret := false;
              for w := 0 to TABCODIGo.Count - 1 do
              begin
                if (ptRound(TCLTCodigo(TABCODIGo[w]).Diarias, 3)
                  = ptRound(Diarias, 3)) then
                begin
                  oVet3.ponto := oVet3.ponto + TCLTCodigo(TABCODIGo[w]).INDCod;
                  tret := true;
                  break;
                end
              end;
              if (tret = false) then
              begin
                if (Diarias > 8) then
                  oVet3.ponto := oVet3.ponto + 'X+'
                else
                begin
                  // ShowMessage('Nao Identificado Simbolo para Horas PAgas:');
                  oVet3.ponto := oVet3.ponto + '? ';
                end;
              end;
            end;
          end
          else
          begin
            for z := Low(VetCod) to High(VetCod) do
              if VetCod[z] <> 'R ' then
              begin
                oVet3.ponto := oVet3.ponto + VetCod[z];
                break;
              end;
          end;
        end;
      end;
    end;
  end;

  adocltponto.Destroy;
end;

function TAtualizaFolha.PegQuantidade(tquadra, tcodser, tnum: string;
  dtaponto, dtafim: TDate): double;
var
  tunid, tcult: string;
begin
  result := 0;
  if trim(tquadra) = '' then
    exit;
  if trim(tcodser) = '' then
    exit;
  tunid := oservico.ServicoUnid(tcodser);
  if trim(tnum) <> '' then
    tcult := oModelo.ModeloCultura(tnum);
  if (copy(tunid, 1, 2) = 'PL') and (trim(tcult) <> '') then
    result := oplantas.PegPlantas(tquadra, tcult)
  else if (copy(tunid, 1, 3) = 'TAR') then
    result := ptRound((2.333 * oAreas.PegHectares(tquadra)), 4)
  else if (copy(tunid, 1, 2) = 'CX') then
    result := ocaixas.PegCaixas(tquadra, dtaponto, dtafim);
end;

function TAtualizaFolha.Atualiza_Tarefa: Boolean;
var
  i, j, z: integer;
  tdemi: Boolean;
  oTarefa: TObjTarefa;
  oCentro: TObjCentro;
  tipo_avulso: Boolean;
  adocltfolha: TAdoDataSet;
  str: string;
begin

  { for i := 0 to campo_mov.Count - 1 do
    begin
    str := 'SELECT * FROM CLTFOLHA WHERE (MONTH(DATA) = '+formatDateTime('mm',TObjPOnto(Campo_Mov[i]).semana)+ ') AND ' +
    ' (YEAR(DATA) = '+formatDateTime('yyyy',TObjPOnto(Campo_Mov[i]).semana)+ ') ORDER BY CENTRO,TRAB';




    if (formatDateTime('yyyymm',TObjPOnto(Campo_Mov[i]).semana) =
    formatDateTime('yyyymm',fim)) then
    begin
    adocltfolha := AdoQuery(dircampotrabalho,str,'');
    with adocltfolha do begin
    TRY
    while (not eof) and (formatDateTime('yyyymm',TObjPOnto(Campo_Mov[i]).semana) =
    formatDateTime('yyyymm',fieldbyName('DATA').asDateTime))
    do
    begin
    if ((FieldbyName('TIPO').isNull) or (FieldbyName('TIPO').asString <> 'D')) then
    begin
    delete;
    FOlhapack := true;
    end
    else
    next;
    try
    formatDateTime('yyyymm',fieldbyName('DATA').asDateTime);
    except
    delete;
    // break;
    end;
    end;

    except
    DataBAseError('Consistencia CLTFOLHA');
    end;
    end;
    end;
    end;


    for i:= 0 to ListaTarefa.Count - 1 do
    begin
    IndTArefa := i;
    oTarefa := TObjTarefa(ListaTarefa.Objects[IndTarefa]);

    tdemi := false;
    tipo_avulso := false;
    with dmTRab.tblCLTCAD do
    begin
    if active = false then active := true;
    indexname := 'ICLTC1';  //
    SetKey;
    FieldbyName('CODCAD').asString := ListaTarefa.Strings[indtarefa];
    if Gotokey then
    begin
    if ((not fieldbyName('DEMI').isNull) and (fieldbyName('DEMI').asDateTime <= inicio)) then
    tdemi := true;
    end
    else
    tipo_avulso := true;
    end;
    if tdemi then
    continue;

    if tipo_avulso then
    begin
    tipo_avulso := false;
    with dmTRab.tblCLTAVULSO do
    begin
    if active = false then active := true;
    indexname := 'IAV1';  //
    SetKey;
    FieldbyName('CODCAD').asString := ListaTarefa.Strings[indtarefa];
    if Gotokey then
    begin
    if ((not fieldbyName('DEMI').isNull) and (fieldbyName('DEMI').asDateTime <= inicio)) then
    tipo_avulso := false
    else
    tipo_avulso := true;
    end
    else
    tipo_avulso := false
    end;
    if not tipo_avulso then
    continue;
    end;




    if (oTarefa.Centros <> nil)  then
    for j := 0 to (oTarefa.Centros.Count -1) do
    begin
    oCentro := TObjCentro(oTarefa.Centros.Objects[j]);
    with oCentro do
    begin
    with dmTRab.tblCLTFolha do
    begin

    append;
    FieldbyName('TRAB').asString    := ListaTarefa[indTarefa];
    FieldbyName('DATA').asDateTime  := Registro.data;
    FieldbyName('SALARIO').asFloat   := Tot_valor;
    FieldbyName('CENTRO').asString   := Registro.FAZMOV;
    FieldbyName('QUADRA').asString   := Registro.BL;
    FieldbyName('NUM_MOD').asString  := Registro.NUM_MOD;
    FieldbyName('CODSER').asString   := Registro.CODSER;
    FieldbyName('QUANT').asFloat     := Tot_quant;
    FieldbyName('SETOR').asString    := SetorAtualData(Registro.FAZMOV,fim);
    FieldbyName('PONTO').asString    := Hist;
    if not Tipo_avulso then
    FieldbyName('TIPO').asString    := 'E'
    else
    begin
    if tipo = 'Q' then
    FieldbyName('TIPO').asString    := 'Q'  // avulso na tarefa
    else
    FieldbyName('TIPO').asString    := 'R';// avulso na diaria
    end;
    post;
    end;
    end;
    oCentro.Registro.Free;
    oCentro.Free;
    end;
    oTarefa.Free;
    end;

    ListaTarefa.clear;
    ListaTarefa.Destroy;
    ListaTarefa := TStringList.Create;
    indTarefa := -1;
  }
end;

function TAtualizaFolha.Atualiza_Folha: Boolean;
var
  totalfolha: double;
  ndias_periodo, dias_uteis, dias_trab, i, j, z, w: integer;
  // esta_em_ferias : boolean;
  tponto: string;
  Vet_Horas, Vet_Salario: TCLTGleba;
  Vet_reg, Vet_SalEduc: TList;
  // retorno dos registros gravados e para finalizar gravando os salrios educacao
  tdias, tsal, tdep, dia_real: double;
  tdemi: Boolean;
  tultAtual: TDateTime;
  pivot: TobjBookMark;
  teduc, tterc, reduc, rterc, maiorrat, trateio: double;
  adoDelete: TAdoCOmmand;
  // adocltcad : TAdoDataSet;
  str: string;
  // _maxid:longint;
  AdoCommand: TAdoCOmmand;
  indcad: integer;
  strselecao: string;

  tfgts_Ferias, tfgts_decimo, tfgts_salario: double;
  tfgts, rfgts: double;
begin

  strselecao := '';
  for i := 0 to ListaSelecao.Count - 1 do
  begin
    strselecao := strselecao + ' (TRAB = ''' + ListaSelecao[i] + ''') ';
    if i < (ListaSelecao.Count - 1) then
      strselecao := strselecao + ' OR ';

  end;
  if (strselecao <> '') then
    strselecao := ' AND ( ' + strselecao + ' ) ';

  // adocltcad := TAdoDataSet.create(self);
  Vet_SalEduc := TList.Create;

  Vet_Salario := TCLTGleba.Create;
  with Vet_Salario do
  begin
    Diarias := 0;
    HorasFe := 0;
    Horas50 := 0;
    DiariasN := 0;
    HorasFeN := 0;
    Horas50N := 0;
    Diarias_ADC := 0;
    Horas100 := 0;
    Horas_Efetivas := 0;
  end;

  dias_uteis := 0;
  for i := 0 to Campo_Mov.Count - 1 do
    dias_uteis := dias_uteis + TObjPonto(Campo_Mov).NDias;

  if NaoGrave = false then
  begin
    adoDelete := TAdoCOmmand.Create(self);

    str := 'DELETE FROM CLTFOLHA WHERE (MONTH(DATA) = ' +
      formatDateTime('mm', fim) + ') AND ' + ' (YEAR(DATA) = ' +
      formatDateTime('yyyy', fim) +
      ') AND ((TIPO = ''D'') OR (alltrim(TIPO) = '''')) ' + strselecao;

    result := true;
    adoDelete.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
      dircampotrabalho + ';';
    adoDelete.CommandText := str;
    try
      try
        adoDelete.Execute;
      except
        result := false;
        raise;
      end;
    finally
      adoDelete.Destroy;
    end;
    if not result then
      exit;

  end;
  str := 'SELECT * FROM CLTFOLHA WHERE (id = null)';

  // esta tabela será trabalhada como desconectada do banco de dados
  adocltfolhageral := AdoQuery_Desconectado(dircampotrabalho, str,
    adocltfolhageral);

  // Tende a evoluir para 15 dias

  ndias_periodo := round(fim - inicio) + 1;

  totalfolha := 0;
  total_ferias := 0;
  total_decimo := 0;
  total_fgts := 0;
  // Tende a evoluir para 15 dias

  for i := 0 to (ListaTRab.Count - 1) do
  begin
    IndTrab := i;

    tponto := '';
    with TObjTrab(ListaTRab.Objects[i]) do
      for j := 0 to Vet3.Count - 1 do
        with TObjVet3(Vet3[j]) do
          tponto := tponto + ponto;

    Vet_Horas := EsteMEsHoras;

    tdias := ptRound((Vet_Horas.Diarias / 8), 2);

    if (tdias <> 0) or (tponto <> '') or (Vet_Horas.HorasFe <> 0) or
      (Vet_Horas.Diarias_ADC <> 0) or (Vet_Horas.GRATIF_ADC <> 0) or
      (Vet_Horas.Horas50 <> 0) or (Vet_Horas.Horas100 <> 0) or (tponto <> '')
    then
    begin
      tsal := 0;
      tdemi := false;
      tdep := 0;
      dias_trab := 0;
      indcad := ListaCad.IndexOf(ListaTRab.Strings[IndTrab]);
      if (indcad = -1) then
      begin
        continue;
      end;
      tsal := TObjCadast(ListaCad.Objects[indcad]).tsal;
      dias_trab := TObjCadast(ListaCad.Objects[indcad]).dias_trab;
      // para os nao demitidos
      dia_real := ptRound(tsal / ndias_periodo, 4);

      // calculo de horas extras simples (ou seja trabalho no domingo e feriados)
      with Vet_Salario do
      begin
        Diarias := 0;
        HorasFe := 0;
        Horas50 := 0;
        DiariasN := 0;
        HorasFeN := 0;
        Horas50N := 0;
        Diarias_ADC := 0;
        GRATIF_ADC := 0;
        Horas100 := 0;
        Horas_Efetivas := 0;
      end;

      Vet_Salario.Diarias := ptRound(((Vet_Horas.Diarias / 8) * dia_real), 2);
      // horas normais
      if (Vet_Horas.Diarias_ADC > 0) then
      begin
        Vet_Salario.Diarias_ADC :=
          ptRound(((Vet_Horas.Diarias_ADC / 8) * dia_real), 2);
      end;
      if (Vet_Horas.GRATIF_ADC > 0) then
      begin
        Vet_Salario.Diarias_ADC := Vet_Salario.Diarias_ADC +
          Vet_Horas.GRATIF_ADC;
      end;

      Vet_Salario.HorasFe := Domingo_HExtra(Vet_Horas.HorasFe, tsal);
      // horas em feriados
      Vet_Salario.Horas50 := Normal_HExtra(Vet_Horas.Horas50, tsal);
      // horas extra 50 %
      if (fim < strtodate('01/01/2012')) then
      begin
        Vet_Salario.Horas100 := Noturno_HExtra(Vet_Horas.Horas100, tsal);
        // horas extra 100 %
      end
      else
      begin
        if ((Vet_Horas.DiariasN + Vet_Horas.HorasFeN + Vet_Horas.Horas50N) > 0)
        then
        begin

          Vet_Salario.DiariasN :=
            ptRound(((Vet_Horas.DiariasN / 8) * dia_real), 2);
          // horas normais
          Vet_Salario.HorasFeN := Domingo_HExtra(Vet_Horas.HorasFeN, tsal);
          // horas em feriados
          Vet_Salario.Horas50N := Normal_HExtra(Vet_Horas.Horas50N, tsal);
          // caculo do adcional noturno                                          // horas extra 50 %
          Vet_Salario.Horas100 :=
            ptRound(((Vet_Salario.DiariasN + Vet_Salario.HorasFeN +
            Vet_Salario.Horas50N) * 0.25), 2);
        end;
      end;
      try

        Vet_reg := Grave_Real_Corrente(Vet_Salario, Vet_Horas,
          TObjCadast(ListaCad.Objects[indcad]).gleba, tponto, tsal, dia_real,
          ndias_periodo, dias_trab, TObjCadast(ListaCad.Objects[indcad]));
      except
        raise;
      end;
      totalfolha := (totalfolha + Vet_Salario.Diarias + Vet_Salario.Diarias_ADC
        + Vet_Salario.HorasFe + Vet_Salario.Horas50 + Vet_Salario.Horas100);
      if Vet_reg.Count > 0 then
      begin
        for j := 0 to Vet_reg.Count - 1 do
        begin
          Vet_SalEduc.add(Vet_reg[j]);

        end;
      end;
    end;
  end;
  tfgts_Ferias := Valor_FGts(total_ferias, fim);
  tfgts_decimo := Valor_FGts(total_decimo, fim);
  // total_fgts := Valor_FGts(totalfolha,fim);
  tfgts_salario := total_fgts;
  // provisionamento do fgts sobre a provisao de ferias e decimo

  // TMulta_FGTS := ptRound(((tfgts + Tfgts_Fe + Tfgts_Dec) * 0.40), 2);
  // RMulta_Fgts := TMulta_FGTS;

  with adocltfolhageral do
  begin

    if totalfolha <> 0 then // gravacao do salario educacao
    begin
      teduc := ptRound(totalfolha * 0.025, 2);
      tterc := ptRound(totalfolha * 0.002, 2);
      // tfgts := total_fgts;
      // rfgts := tfgts;
      reduc := teduc;
      rterc := tterc;
      pivot := nil;
      maiorrat := 0;
      for j := 0 to Vet_SalEduc.Count - 1 do
      begin
        GotoBookMark(TobjBookMark(Vet_SalEduc[j]).bmark);
        trateio := ((FieldbyName('SALARIO').asFloat + FieldbyName('GRATIF')
          .asFloat + FieldbyName('VLR_HXA').asFloat + FieldbyName('VLR_HXS')
          .asFloat + FieldbyName('VLR_HXN').asFloat) / totalfolha);
        edit;
        FieldbyName('EDUC').asFloat := ptRound(trateio * teduc, 2);
        FieldbyName('TERC').asFloat := ptRound(trateio * tterc, 2);
        // FieldbyName('FGTS').asFloat := ptRound(trateio * tfgts, 2);
        post;
        reduc := reduc - FieldbyName('EDUC').asFloat;
        rterc := rterc - FieldbyName('TERC').asFloat;
        // rfgts := rfgts - FieldbyName('FGTS').asFloat;
        if trateio > maiorrat then
        begin
          maiorrat := trateio;
          pivot := TobjBookMark(Vet_SalEduc[j]); // GetBookMark;
        end;
      end;
      if pivot <> nil then
      begin
        GotoBookMark(pivot.bmark);
        edit;
        if reduc <> 0 then
          FieldbyName('EDUC').asFloat := FieldbyName('EDUC').asFloat + reduc;

        if rterc <> 0 then
          FieldbyName('TERC').asFloat := FieldbyName('TERC').asFloat + rterc;
        // if rfgts <> 0 then
        // FieldbyName('FGTS').asFloat := FieldbyName('FGTS').asFloat + ptRound(rfgts,2);

        post;
      end;

    end;
    if total_ferias <> 0 then // gravacao do educacao e terc da prov_ferias
    begin
      teduc := ptRound(total_ferias * 0.027, 2);
      reduc := teduc;
      tfgts := tfgts_Ferias;
      rfgts := tfgts;
      // rterc := tterc;
      pivot := nil;
      maiorrat := 0;
      for j := 0 to Vet_SalEduc.Count - 1 do
      begin
        GotoBookMark(TobjBookMark(Vet_SalEduc[j]).bmark);
        trateio := (FieldbyName('FERIAS').asFloat / total_ferias);
        edit;
        FieldbyName('EDUC_FE').asFloat := ptRound(trateio * teduc, 2);
        FieldbyName('FGTS_FE').asFloat := ptRound(trateio * tfgts, 2);
        post;
        reduc := reduc - FieldbyName('EDUC_FE').asFloat;
        rfgts := rfgts - FieldbyName('FGTS_FE').asFloat;
        if trateio > maiorrat then
        begin
          maiorrat := trateio;
          pivot := TobjBookMark(Vet_SalEduc[j]); // GetBookMark;
        end;
      end;
      if pivot <> nil then
      begin
        GotoBookMark(pivot.bmark);
        edit;
        if reduc <> 0 then
          FieldbyName('EDUC_FE').asFloat := FieldbyName('EDUC_FE')
            .asFloat + reduc;
        if rfgts <> 0 then
          FieldbyName('FGTS_FE').asFloat := FieldbyName('FGTS_FE').asFloat +
            ptRound(rfgts, 2);

        post;
      end;

    end;
    if total_decimo <> 0 then // gravacao do educacao e terc da prov_ferias
    begin
      teduc := ptRound(total_decimo * 0.027, 2);
      reduc := teduc;
      tfgts := tfgts_decimo;
      rfgts := tfgts;

      pivot := nil;
      maiorrat := 0;
      for j := 0 to Vet_SalEduc.Count - 1 do
      begin
        GotoBookMark(TobjBookMark(Vet_SalEduc[j]).bmark);
        trateio := (FieldbyName('DECIMO').asFloat / total_decimo);
        edit;
        FieldbyName('EDUC_DEC').asFloat := ptRound(trateio * teduc, 2);
        FieldbyName('FGTS_DEC').asFloat := ptRound(trateio * tfgts, 2);
        post;
        reduc := reduc - FieldbyName('EDUC_DEC').asFloat;
        rfgts := rfgts - FieldbyName('FGTS_DEC').asFloat;
        if trateio > maiorrat then
        begin
          maiorrat := trateio;
          pivot := TobjBookMark(Vet_SalEduc[j]); // GetBookMark;
        end;
      end;
      if pivot <> nil then
      begin
        GotoBookMark(pivot.bmark);
        edit;
        if reduc <> 0 then
          FieldbyName('EDUC_DEC').asFloat := FieldbyName('EDUC_DEC')
            .asFloat + reduc;
        if rfgts <> 0 then
          FieldbyName('FGTS_DEC').asFloat := FieldbyName('FGTS_DEC').asFloat +
            ptRound(rfgts, 2);

        post;
      end;

    end;

    if (tfgts_Ferias + tfgts_decimo + tfgts_salario) <> 0 then
    // gravacao do educacao e terc da prov_ferias
    begin

      total_fgts := tfgts_Ferias + tfgts_decimo + tfgts_salario;
      tfgts := ptRound(total_fgts * 0.50, 2);;
      rfgts := tfgts;

      pivot := nil;
      maiorrat := 0;
      for j := 0 to Vet_SalEduc.Count - 1 do
      begin
        GotoBookMark(TobjBookMark(Vet_SalEduc[j]).bmark);
        trateio := ((FieldbyName('FGTS').asFloat + FieldbyName('FGTS_FE')
          .asFloat + FieldbyName('FGTS_DEC').asFloat) / total_fgts);
        edit;
        FieldbyName('MULTA_FGTS').asFloat := ptRound(trateio * tfgts, 2);
        post;
        rfgts := rfgts - FieldbyName('MULTA_FGTS').asFloat;
        if trateio > maiorrat then
        begin
          maiorrat := trateio;
          pivot := TobjBookMark(Vet_SalEduc[j]); // GetBookMark;
        end;
      end;
      if pivot <> nil then
      begin
        GotoBookMark(pivot.bmark);
        edit;
        if rfgts <> 0 then
          FieldbyName('MULTA_FGTS').asFloat := FieldbyName('MULTA_FGTS')
            .asFloat + rfgts;

        post;
      end;

    end;

  end;

  if NaoGrave = false then
  begin

    AdoCommand := TAdoCOmmand.Create(self);
    AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
      dircampotrabalho + ';';
    _maxid := MaxId(dircampotrabalho, 'SELECT MAX(ID) FROM CLTFOLHA');
    // inclua todos de uma só vez..
    with adocltfolhageral do
    begin
      First;
      while not eof do
      begin
        _maxid := _maxid + 1;
        edit;
        FieldbyName('ID').AsInteger := _maxid;
        FieldbyName('TIPO').asString := 'D';
        post;

        str := ConstruaInclusao(adocltfolhageral, 'CLTFOLHA');

        AdoCommand.CommandText := str;
        try
          AdoCommand.Execute;
        except
          raise
        end;
        next;
      end;
    end;

  end;
  for i := 0 to ListaTRab.Count - 1 do
  begin
    if ListaTRab.Objects[i] <> nil then
    begin
      for j := 0 to TObjTrab(ListaTRab.Objects[i]).Vet2.Count - 1 do
      begin
        if TObjTrab(ListaTRab.Objects[i]).Vet2.Objects[j] <> nil then
        begin
          for z := 0 to TObjGleba(TObjTrab(ListaTRab.Objects[i]).Vet2.Objects[j]
            ).semana.Count - 1 do
          begin
            TCLTGleba(TObjGleba(TObjTrab(ListaTRab.Objects[i]).Vet2.Objects[j])
              .semana[z]).Free;
          end;
          TObjGleba(TObjTrab(ListaTRab.Objects[i]).Vet2.Objects[j]).Free;
        end;
      end;
      for j := 0 to TObjTrab(ListaTRab.Objects[i]).Vet3.Count - 1 do
      begin
        if TObjTrab(ListaTRab.Objects[i]).Vet3[j] <> nil then
        begin
          for z := 0 to TObjVet3(TObjTrab(ListaTRab.Objects[i]).Vet3[j])
            .Dados.Count - 1 do
          begin
            TDiaCodigo(TObjVet3(TObjTrab(ListaTRab.Objects[i]).Vet3[j])
              .Dados[z]).Free;
          end;
          TObjVet3(TObjTrab(ListaTRab.Objects[i]).Vet3[j]).Free;
        end;
      end;
      if TObjTrab(ListaTRab.Objects[i]).Vet7 <> nil then
        TObjFI(TObjTrab(ListaTRab.Objects[i]).Vet7).Free;
      TObjTrab(ListaTRab.Objects[i]).Free;
    end;
  end;
  ListaTRab.Clear;
  // adocltcad.Destroy;

end;

function TAtualizaFolha.Grave_Real_Corrente(SalMes, horasMes: TCLTGleba;
  tcentro, tponto: string; tsal, dia_real: double;
  ndias_periodo, dias_trab: integer; objcad: TObjCadast): TList;
var
  ttrab, tsetoratual: string;
  tdata: TDateTime;
  tfgts, tsalario, tsalfam, tinss, tFerias, TDecimo, tsalariorateio, trateio,
    tIRFONTE, R_IRFONTE: double;
  tFERIAS_INSS, TDECIMO_INSS: double;

  R_Fgts, R_SalFam, R_Inss, R_Ferias, R_Salario, R_DEcimo, maiorrateio: double;

  i, ind_gleba, i_semana, tdepend: integer;
  Vet_Horas, Vet_Salario, vet_tot, RSALMES, oCLTGLEBA: TCLTGleba;
  Tfgts_Fe, RFgts_fE, Tfgts_Dec, RFgts_Dec, TMulta_FGTS, RMulta_Fgts: double;
  tcampo: string;
  HorasEfetivas, Reg_HXS, Reg_HXA, Reg_HXN, Reg_Centro, Reg_SAlario, Vet_reg,
    Reg_Gratif: TList;

  oTrab: TObjTrab;
  oGleba: TObjGleba;
  regPivot, obook: TobjBookMark;

  ovaloresFerias: TObjFerias;
  // objcad :TobjCadast;
  InssSalContrib: double;
  // indcad : integer;
  salario_ferias: double;
  rateio_ferias: Boolean;
begin

  result := TList.Create;
  Reg_HXS := TList.Create;
  Reg_HXA := TList.Create;
  Reg_HXN := TList.Create;
  Reg_Centro := TList.Create;
  Reg_SAlario := TList.Create;
  Reg_Gratif := TList.Create;

  // indcad := ListaCad.IndexOf(ListaTRab[IndTRab]);
  // if (ListaTRab[IndTRab] = '8774') then
  // InssSalContrib := 0;
  // if indcad > -1 then
  // objcad := TObjCadast(ListaCad[indcad])
  // else
  // exit;

  if (SalMes.Diarias + SalMes.Diarias_ADC + SalMes.HorasFe + SalMes.Horas50 +
    SalMes.Horas100) = 0 then
  begin
    with adocltfolhageral do
    begin
      append;
      FieldbyName('TRAB').asString := ListaTRab[IndTrab];
      FieldbyName('DATA').AsDateTime := fim;
      FieldbyName('CENTRO').asString := tcentro;
      FieldbyName('SETOR').asString := oSetores.SetorAtualData(tcentro, fim);
      FieldbyName('CENTRO').asString := tcentro;
      oTrab := TObjTrab(ListaTRab.Objects[IndTrab]);
      if (oTrab.Vet2.Count > 0) then // para cada gleba/bloco/setor
      begin
        oGleba := TObjGleba(oTrab.Vet2.Objects[0]);
        FieldbyName('NUM_MOD').asString := oGleba.NUM_MOD;
        FieldbyName('CODSER').asString := oGleba.CODSER;
      end;
      // verifica se está de ferias
      if objcad.emferias then
      begin
        ovaloresFerias := ValoresFerias(ListaTRab[IndTrab], fim);
        // tFerias := tFerias +
        // ptRound(((ovaloresFerias.Prov_Ferias / 12) * 1.3333), 2);
        // TDecimo := TDecimo + ptRound((ovaloresFerias.Prov_Ferias / 12), 2);
        total_ferias := total_ferias +
          ptRound(((ovaloresFerias.Prov_Ferias / 12) * 1.3333), 2);
        total_decimo := total_decimo +
          ptRound((ovaloresFerias.Prov_Ferias / 12), 2);
        FieldbyName('FERIAS').asFloat :=
          ptRound(((ovaloresFerias.Prov_Ferias / 12) * 1.3333), 2);
        FieldbyName('DECIMO').asFloat :=
          ptRound((ovaloresFerias.Prov_Ferias / 12), 2);
        // FieldbyName('FGTS_FE').asFloat := Valor_FGts(FieldbyName('FERIAS').asFloat, fim);
        // FieldbyName('FGTS_DEC').asFloat := Valor_FGts(FieldbyName('DECIMO').asFloat, fim);
      end;

      FieldbyName('PONTO').asString := tponto;
      try
        FieldbyName('FALTAS').AsInteger :=
          TObjTrab(ListaTRab.Objects[IndTrab]).Vet7.FI;
      except
      end;
      post;
      obook := TobjBookMark.Create;
      obook.bmark := GetBookMark;
      result.add(obook);
    end;
    exit;
  end;

  RSALMES := TCLTGleba.Create;
  vet_tot := TCLTGleba.Create;
  Vet_Horas := TCLTGleba.Create;
  Vet_Salario := TCLTGleba.Create;

  RSALMES.Diarias := SalMes.Diarias;
  RSALMES.HorasFe := SalMes.HorasFe;
  RSALMES.Horas50 := SalMes.Horas50;
  RSALMES.Horas100 := SalMes.Horas100;
  RSALMES.Diarias_ADC := SalMes.Diarias_ADC;

  with vet_tot do
  begin
    Diarias := 0;
    Diarias_ADC := 0;
    GRATIF_ADC := 0;
    HorasFe := 0;
    Horas50 := 0;
    DiariasN := 0;
    HorasFeN := 0;
    Horas50N := 0;

    Horas100 := 0;
    Horas_Efetivas := 0;
  end;

  HorasEfetivas := TList.Create;

  for i := 0 to Campo_Mov.Count - 1 do
  begin
    oCLTGLEBA := EstaSemanaHoras(i);
    with oCLTGLEBA do
    begin
      if VlrDiaria = 0 then
        VlrDiaria := dia_real;
      Diarias := ptRound(((Diarias / 8) * VlrDiaria), 2);
      Diarias_ADC := ptRound(((Diarias_ADC / 8) * VlrDiaria), 2);
      if (GRATIF_ADC > 0) then
        Diarias_ADC := Diarias_ADC + GRATIF_ADC;
    end;
    HorasEfetivas.add(oCLTGLEBA);
  end;

  // parte do salario ganho sem que tenha sido efetivamente trabalhado
  // ?? est'a incompleto deverias considerar as horas efetivamente trabalhadas incluindo extra
  tsalariorateio := 0;
  for i := 0 to HorasEfetivas.Count - 1 do
  begin
    oCLTGLEBA := HorasEfetivas[i];
    with oCLTGLEBA do
    begin
      if Horas_Efetivas <> 0 then
        tsalariorateio := tsalariorateio + Diarias;
    end;

  end;
  tsalariorateio := (RSALMES.Diarias - tsalariorateio);
  if tsalariorateio < 0 then
    tsalariorateio := 0;

  oTrab := TObjTrab(ListaTRab.Objects[IndTrab]);

  // calcule os valores de salario para cada centro de resultado
  for ind_gleba := 0 to oTrab.Vet2.Count - 1 do // para cada gleba/bloco/setor
  begin
    oGleba := TObjGleba(oTrab.Vet2.Objects[ind_gleba]);
    with Vet_Horas do
    begin
      Diarias := 0;
      Diarias_ADC := 0;
      HorasFe := 0;
      Horas50 := 0;
      DiariasN := 0;
      HorasFeN := 0;
      Horas50N := 0;
      GRATIF_ADC := 0;
      Horas100 := 0;
      Horas_Efetivas := 0;
      Quant := 0;
    end;
    with Vet_Salario do
    begin
      Diarias := 0;
      Diarias_ADC := 0;
      GRATIF_ADC := 0;
      HorasFe := 0;
      Horas50 := 0;
      DiariasN := 0;
      HorasFeN := 0;
      Horas50N := 0;
      Horas100 := 0;
      Horas_Efetivas := 0;
      Quant := 0;
    end;
    // verifca as horas efetivas de cada gleba servico
    for i_semana := 0 to oGleba.semana.Count - 1 do
    begin
      oCLTGLEBA := TCLTGleba(oGleba.semana[i_semana]);
      Vet_Horas.Horas_Efetivas := Vet_Horas.Horas_Efetivas +
        oCLTGLEBA.Horas_Efetivas;
    end;

    for i_semana := 0 to oGleba.semana.Count - 1 do
    begin
      oCLTGLEBA := TCLTGleba(oGleba.semana[i_semana]);
      with oCLTGLEBA do
      begin
        Vet_Horas.Diarias := Vet_Horas.Diarias + Diarias;
        Vet_Horas.Diarias_ADC := Vet_Horas.Diarias_ADC + Diarias_ADC;
        Vet_Horas.GRATIF_ADC := Vet_Horas.GRATIF_ADC + GRATIF_ADC;
        Vet_Horas.HorasFe := Vet_Horas.HorasFe + HorasFe;
        Vet_Horas.Horas50 := Vet_Horas.Horas50 + Horas50;
        Vet_Horas.DiariasN := Vet_Horas.DiariasN + DiariasN;
        Vet_Horas.HorasFeN := Vet_Horas.HorasFeN + HorasFeN;
        Vet_Horas.Horas50N := Vet_Horas.Horas50N + Horas50N;

        Vet_Horas.Horas100 := Vet_Horas.Horas100 + Horas100;
        Vet_Horas.Quant := Vet_Horas.Quant + Quant;
        if VlrDiaria = 0 then
          VlrDiaria := dia_real;
        Vet_Salario.Diarias := Vet_Salario.Diarias +
          ptRound(((Diarias / 8) * VlrDiaria), 2);
        Vet_Salario.Diarias_ADC := Vet_Salario.Diarias_ADC +
          ptRound(((Diarias_ADC / 8) * VlrDiaria), 2);
        Vet_Salario.Diarias_ADC := Vet_Salario.Diarias_ADC + GRATIF_ADC;
        Vet_Salario.HorasFe := Vet_Salario.HorasFe + Domingo_HExtra(HorasFe,
          tsal); // horas em feriados
        Vet_Salario.Horas50 := Vet_Salario.Horas50 + Normal_HExtra(Horas50,
          tsal); // horas extra 50 %
        if (fim < strtodate('01/01/2012')) then
        begin
          Vet_Salario.Horas100 := Vet_Salario.Horas100 +
            Noturno_HExtra(Horas100, tsal); // horas extra 100 %
        end
        else
        begin
          if ((Vet_Horas.DiariasN + Vet_Horas.HorasFeN + Vet_Horas.Horas50N) > 0)
          then
          begin
            Vet_Salario.DiariasN := Vet_Salario.DiariasN +
              ptRound(((Diarias / 8) * VlrDiaria), 2);
            Vet_Salario.HorasFeN := Vet_Salario.HorasFeN +
              Domingo_HExtra(HorasFe, tsal); // horas em feriados
            Vet_Salario.Horas50N := Vet_Salario.Horas50N +
              Normal_HExtra(Horas50, tsal); // horas extra 50 %

            // caculo do adcional noturno                                          // horas extra 50 %
            Vet_Salario.Horas100 :=
              ptRound((Vet_Salario.DiariasN + Vet_Salario.HorasFeN +
              Vet_Salario.Horas50N) * 0.25, 2);
          end;
        end;
      end;

    end;

    if (Vet_Salario.Diarias + Vet_Salario.Diarias_ADC + Vet_Salario.HorasFe +
      Vet_Salario.Horas50 + Vet_Salario.Horas100) <> 0 then
    begin
      with adocltfolhageral do
      begin
        append;
        FieldbyName('TRAB').asString := ListaTRab[IndTrab];
        FieldbyName('DATA').AsDateTime := fim;
        FieldbyName('HX').asFloat := Vet_Horas.Diarias;
        FieldbyName('SALARIO').asFloat := Vet_Salario.Diarias;
        FieldbyName('GRATIF').asFloat := Vet_Salario.Diarias_ADC;
        FieldbyName('HXS').asFloat := Vet_Horas.HorasFe;
        FieldbyName('VLR_HXS').asFloat := Vet_Salario.HorasFe;
        FieldbyName('HXA').asFloat := Vet_Horas.Horas50;
        FieldbyName('VLR_HXA').asFloat := Vet_Salario.Horas50;
        FieldbyName('HXN').asFloat := Vet_Horas.Horas100;
        FieldbyName('VLR_HXN').asFloat := Vet_Salario.Horas100;
        FieldbyName('CENTRO').asString := oGleba.FAZMOV;
        FieldbyName('QUADRA').asString := oGleba.BL;
        FieldbyName('NUM_MOD').asString := oGleba.NUM_MOD;
        FieldbyName('CODSER').asString := oGleba.CODSER;
        FieldbyName('QUANT').asFloat := Vet_Horas.Quant;
        FieldbyName('HEFETIVA').asFloat := Vet_Horas.Horas_Efetivas;

        FieldbyName('SETOR').asString := copy(oGleba.FAZMOV, 1, 2);
        // oSetores.SetorAtualData(oGleba.FAZMOV,fim);

        try
          post;
        except // MyClass.Free;
        end;
        obook := TobjBookMark.Create;
        obook.bmark := GetBookMark;
        result.add(obook);
        with RSALMES do
        begin
          Diarias := Diarias - FieldbyName('SALARIO').asFloat;
          Diarias_ADC := Diarias_ADC - FieldbyName('GRATIF').asFloat;
          HorasFe := HorasFe - FieldbyName('VLR_HXS').asFloat;
          Horas50 := Horas50 - FieldbyName('VLR_HXA').asFloat;
          Horas100 := Horas100 - FieldbyName('VLR_HXN').asFloat;
        end;
        with vet_tot do
        begin
          Diarias := Diarias + FieldbyName('SALARIO').asFloat;
          Diarias_ADC := Diarias_ADC - FieldbyName('GRATIF').asFloat;
          HorasFe := HorasFe + FieldbyName('VLR_HXS').asFloat;
          Horas50 := Horas50 + FieldbyName('VLR_HXA').asFloat;
          Horas100 := Horas100 + FieldbyName('VLR_HXN').asFloat;
        end;

        Reg_Centro.add(obook);
        if FieldbyName('SALARIO').asFloat <> 0 then
          Reg_SAlario.add(obook);
        if FieldbyName('GRATIF').asFloat <> 0 then
          Reg_Gratif.add(obook);
        if FieldbyName('VLR_HXS').asFloat <> 0 then
          Reg_HXS.add(obook);
        if FieldbyName('VLR_HXA').asFloat <> 0 then
          Reg_HXA.add(obook);
        if FieldbyName('VLR_HXN').asFloat <> 0 then
          Reg_HXN.add(obook);

      end;
    end;
  end;
  with adocltfolhageral do
  begin
    if (Reg_SAlario.Count > 0) and (RSALMES.Diarias <> 0) then
    begin
      GotoBookMark(TobjBookMark(Reg_SAlario[Reg_SAlario.Count - 1]).bmark);
      edit;
      FieldbyName('SALARIO').asFloat := FieldbyName('SALARIO').asFloat +
        RSALMES.Diarias;
      try
        post;
      except
      end;
      vet_tot.Diarias := vet_tot.Diarias + RSALMES.Diarias;
    end;
    if (Reg_Gratif.Count > 0) and (RSALMES.Diarias_ADC <> 0) then
    begin
      GotoBookMark(TobjBookMark(Reg_Gratif[Reg_Gratif.Count - 1]).bmark);
      edit;
      FieldbyName('GRATIF').asFloat := FieldbyName('GRATIF').asFloat +
        RSALMES.Diarias_ADC;
      try
        post;
      except
      end;
      vet_tot.Diarias_ADC := vet_tot.Diarias_ADC + RSALMES.Diarias_ADC;
    end;
    if (Reg_HXS.Count > 0) and (RSALMES.HorasFe <> 0) then
    begin
      GotoBookMark(TobjBookMark(Reg_HXS[Reg_HXS.Count - 1]).bmark);
      edit;
      FieldbyName('VLR_HXS').asFloat := FieldbyName('VLR_HXS').asFloat +
        RSALMES.HorasFe;
      try
        post;
      except

      end;
      vet_tot.HorasFe := vet_tot.HorasFe + RSALMES.HorasFe;
    end;
    if (Reg_HXA.Count > 0) and (RSALMES.Horas50 <> 0) then
    begin
      GotoBookMark(TobjBookMark(Reg_HXA[Reg_HXA.Count - 1]).bmark);
      edit;
      FieldbyName('VLR_HXA').asFloat := FieldbyName('VLR_HXA').asFloat +
        RSALMES.Horas50;
      try
        post;
      except

      end;

      vet_tot.Horas50 := vet_tot.Horas50 + RSALMES.Horas50;
    end;
    if (Reg_HXN.Count > 0) and (RSALMES.Horas100 <> 0) then
    begin
      GotoBookMark(TobjBookMark(Reg_HXN[Reg_HXN.Count - 1]).bmark);
      edit;
      FieldbyName('VLR_HXN').asFloat := FieldbyName('VLR_HXN').asFloat +
        RSALMES.Horas100;
      try
        post;
      except
      end;

      vet_tot.Horas50 := vet_tot.Horas100 + RSALMES.Horas100;
    end;
  end;

  R_Salario := SalMes.Diarias + SalMes.HorasFe + SalMes.Horas50 +
    SalMes.Horas100 + SalMes.Diarias_ADC;
  tsalario := R_Salario;
  tFERIAS_INSS := ptRound(((tsalario / 12) * 1.333), 2);
  tFerias := tFERIAS_INSS; // + ptRound((0.027 * tFERIAS_INSS), 2);
  TDECIMO_INSS := ptRound((tsalario / 12), 2);
  TDecimo := TDECIMO_INSS; // + ptRound((0.027 * TDECIMO_INSS), 2);

  /// ENTRAR O CONCEITO DE SALARIO CONTRIBUIÇAO
  // O SEJA SE O EMPREGADO NESTE MES TEVE OGOZO DE FERIAS //
  // O VALOR DAS FERIAS // O INSS TEM QUE SER RECALCULADO E
  // A DIFERENCA LANCADO NO SALARIO CONTRIBUICAO

  salario_ferias := 0; // valor virtual que será utilizado para o rateio
  // de provisoes de ferias e decimo quando o trabalhador estiver em gozo de ferias

  tinss := CalcInss(fim, tsalario);
  R_Inss := tinss;
  tIRFONTE := CalcIRF(ListaTRab[IndTrab], fim, tsalario, tinss);
  R_IRFONTE := tIRFONTE;

  tfgts := Valor_FGts(tsalario, fim);
  R_Fgts := tfgts;

  total_fgts := total_fgts + tfgts;

  tsalfam := 0;

  if not objcad.emferias then
  begin
    tdepend := objcad.ndepend;
    // Pesquise_Dep(ListaTRab[indTRab],fim);  // pg_110b.prg
    IF tdepend > 0 then
    begin
      tsalfam := Calc_SalFAm(fim, tsalario, tdepend);
      if dias_trab <> 0 then
        tsalfam := ptRound((dias_trab / ndias_periodo) * tsalfam, 2);
    end;
  end
  else
  begin
    if (fim >= strtodate('01/04/2009')) then
    begin
      ovaloresFerias := ValoresFerias(ListaTRab[IndTrab], fim);

      // verifica se a faixa de contribuição p/ desc.INSS mudou!
      InssSalContrib := CalcInss(fim, (ovaloresFerias.Salcontrib + tsalario));
      if (InssSalContrib >= (ovaloresFerias.INSS + tinss)) then
      begin // analise a diferença à maior
        InssSalContrib := InssSalContrib - (ovaloresFerias.INSS + tinss);
        If InssSalContrib > 0.02 then // se a dif.for maior q 0,02
        begin
          tinss := tinss + InssSalContrib;
          R_Inss := tinss;
        end;
      end
      else
      begin
        // tinss := InssSalContrib - ovaloresFerias.INSS;
        R_Inss := InssSalContrib - ovaloresFerias.INSS; // tinss;
      end;
      // calcula se o salario familia mudou de faixa em função do Salario Contrib. (ferias+salario)
      tdepend := objcad.ndepend;
      // Pesquise_Dep(ListaTRab[indTRab],fim);  // pg_110b.prg
      IF tdepend > 0 then
      begin
        tsalfam := Calc_SalFAm(fim,
          (tsalario + ovaloresFerias.Salcontrib), tdepend);
        if (tsalfam > ovaloresFerias.SALFAM) then
        begin // diferença a mais pago no SALFAM . OQUE FAZER???
          tsalfam := (tsalfam - ovaloresFerias.SALFAM);
        end
        else
          tsalfam := 0;

      end;

      salario_ferias := ovaloresFerias.Prov_Ferias;
    end;
  end;
  R_SalFam := tsalfam;

  maiorrateio := 0;
  regPivot := nil;

  // verifica se existe algum lançamento de férias isolado
  // e afere tudo aí

  // // usarei o R_FERIAS E R_DECIMO para auxiliar nesta passagem...
  // R_Ferias := tFerias;
  // R_DEcimo := TDecimo;

  rateio_ferias := false;
  if (salario_ferias <> 0) then
  begin
    for i := 0 TO Reg_Centro.Count - 1 do
    begin
      with adocltfolhageral do
      begin
        GotoBookMark(TobjBookMark(Reg_Centro[i]).bmark);

        if ((FieldbyName('SALARIO').asFloat + FieldbyName('GRATIF').asFloat +
          FieldbyName('VLR_HXA').asFloat + FieldbyName('VLR_HXS').asFloat +
          FieldbyName('VLR_HXN').asFloat) = 0) then
        begin
          edit;
          FieldbyName('FERIAS').asFloat :=
            ptRound(((ovaloresFerias.Prov_Ferias / 12) * 1.3333), 2);
          FieldbyName('DECIMO').asFloat :=
            ptRound((ovaloresFerias.Prov_Ferias / 12), 2);

          // FieldbyName('FGTS_FE').asFloat := Valor_FGts(FieldbyName('FERIAS').asFloat, fim);
          // FieldbyName('FGTS_DEC').asFloat := Valor_FGts(FieldbyName('DECIMO').asFloat, fim);

          post;
          total_ferias := total_ferias + FieldbyName('FERIAS').asFloat;
          total_decimo := total_decimo + FieldbyName('DECIMO').asFloat;;

          salario_ferias := 0;
          rateio_ferias := true;
          break;
        end;

      end;
    end;
    if (not rateio_ferias) then
    begin
      tFerias := tFerias +
        ptRound(((ovaloresFerias.Prov_Ferias / 12) * 1.3333), 2);
      TDecimo := TDecimo + ptRound((ovaloresFerias.Prov_Ferias / 12), 2);
    end;
  end;
  // usei o r_ferias e r_decimo para acrescentar o valor das parcelas que
  // porconta do lancamento de valor salario zero do pessoal com gozo integeral de ferias no mes
  // calcula fgts sobre provisão
  // Tfgts_Fe := Valor_FGts(tFerias, fim);
  // RFgts_fE := Tfgts_Fe;

  // Tfgts_Dec := Valor_FGts(tDEcimo, fim);
  // RFgts_Dec := Tfgts_Dec;

  total_ferias := total_ferias + tFerias;
  total_decimo := total_decimo + TDecimo;

  //
  R_Ferias := tFerias;
  R_DEcimo := TDecimo;






  // provisionamento do fgts sobre a provisao de ferias e decimo

  // TMulta_FGTS := ptRound(((tfgts + Tfgts_Fe + Tfgts_Dec) * 0.40), 2);
  // RMulta_Fgts := TMulta_FGTS;





  // tsalario := tsalario + salario_ferias;

  // rateio_ferias := false;

  for i := 0 TO Reg_Centro.Count - 1 do
  begin
    with adocltfolhageral do
    begin
      GotoBookMark(TobjBookMark(Reg_Centro[i]).bmark);

      trateio := (FieldbyName('SALARIO').asFloat + FieldbyName('GRATIF').asFloat
        + FieldbyName('VLR_HXA').asFloat + FieldbyName('VLR_HXS').asFloat +
        FieldbyName('VLR_HXN').asFloat) / tsalario;

      edit;
      FieldbyName('FGTS').asFloat := ptRound(trateio * tfgts, 2);
      FieldbyName('SALFAM').asFloat := ptRound(trateio * tsalfam, 2);
      FieldbyName('INSS').asFloat := ptRound(trateio * tinss, 2);
      FieldbyName('IRFONTE').asFloat := ptRound(trateio * tIRFONTE, 2);
      FieldbyName('FERIAS').asFloat := ptRound(trateio * tFerias, 2);
      FieldbyName('DECIMO').asFloat := ptRound(trateio * TDecimo, 2);
      // FieldbyName('FGTS_FE').asFloat := ptRound(trateio * Tfgts_Fe, 2);
      // FieldbyName('FGTS_DEC').asFloat := ptRound(trateio * Tfgts_Dec, 2);
      // FieldbyName('MULTA_FGTS').asFloat := ptRound(trateio * TMulta_FGTS, 2);
      try
        post;
      except
      end;

      IF maiorrateio < trateio then
      begin
        maiorrateio := trateio;
        regPivot := TobjBookMark(Reg_Centro[i]);
      end;
      R_Fgts := R_Fgts - FieldbyName('FGTS').asFloat;
      R_SalFam := R_SalFam - FieldbyName('SALFAM').asFloat;
      R_Inss := R_Inss - FieldbyName('INSS').asFloat;
      R_IRFONTE := R_IRFONTE - FieldbyName('IRFONTE').asFloat;
      R_Ferias := R_Ferias - FieldbyName('FERIAS').asFloat;
      R_DEcimo := R_DEcimo - FieldbyName('DECIMO').asFloat;
      // RFgts_fE := RFgts_fE - FieldbyName('FGTS_FE').asFloat;
      // RFgts_Dec := RFgts_Dec - FieldbyName('FGTS_DEC').asFloat;
      // RMulta_Fgts := RMulta_Fgts - FieldbyName('MULTA_FGTS').asFloat;
    end;
  END;

  if regPivot <> nil then
  begin
    with adocltfolhageral do
    begin
      GotoBookMark(regPivot.bmark);
      edit;
      FieldbyName('FGTS').asFloat := FieldbyName('FGTS').asFloat + R_Fgts;
      FieldbyName('INSS').asFloat := FieldbyName('INSS').asFloat + R_Inss;
      FieldbyName('IRFONTE').asFloat := FieldbyName('IRFONTE').asFloat +
        R_IRFONTE;
      FieldbyName('SALFAM').asFloat := FieldbyName('SALFAM').asFloat + R_SalFam;
      FieldbyName('FERIAS').asFloat := FieldbyName('FERIAS').asFloat + R_Ferias;
      FieldbyName('DECIMO').asFloat := FieldbyName('DECIMO').asFloat + R_DEcimo;
      // FieldbyName('FGTS_FE').asFloat := FieldbyName('FGTS_FE').asFloat
      // + RFgts_fE;
      // FieldbyName('FGTS_DEC').asFloat := FieldbyName('FGTS_DEC').asFloat +
      // RFgts_Dec;
      // FieldbyName('MULTA_FGTS').asFloat := FieldbyName('MULTA_FGTS').asFloat +
      // RMulta_Fgts;
      FieldbyName('PONTO').asString := tponto;
      try
        FieldbyName('FALTAS').AsInteger :=
          TObjTrab(ListaTRab.Objects[IndTrab]).Vet7.FI;
      except
      end;

      try
        post;
      except
      end;

      // FreeBookMark(regPivot);
    end;
  end;

  Reg_HXS.Destroy;
  Reg_HXA.Destroy;
  Reg_HXN.Destroy;
  Reg_Centro.Destroy;
  Reg_SAlario.Destroy;
  Reg_Gratif.Destroy;

end;

function TAtualizaFolha.Pesquise_IRDep(tcod: string; tdata: TDateTime): integer;
var
  ano, mes, dia, anoH, mesH, DiaH: word;
  dataano: TDate;
  ndep: integer;
  adoIrDepend: TAdoDataSet;
  str: string;
begin
  result := 0;
  dataano := 0;
  ndep := 0;

  adoIrDepend := TAdoDataSet.Create(self);
  str := 'SELECT * FROM IRDEPEND WHERE CODCAD = ''' + tcod + '''';
  adoIrDepend := AdoQueryLocal(adoIrDepend, dircampotrabalho, str);
  with adoIrDepend do
  begin
    First;
    while not eof do
    begin
      if (FieldbyName('DATA').isnull) or
        (formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime) >
        formatDateTime('yyyymm', tdata)) then
      begin
        next;
        continue;
      end;
      dataano := FieldbyName('DATA').AsDateTime;
      ndep := FieldbyName('NDEPEND').AsInteger;
      next;
    end;

    if dataano <> 0 then
      result := ndep;

  end;
  adoIrDepend.Destroy;
end;

function TAtualizaFolha.Pesquise_Dep(tcod: string; tdata: TDateTime): integer;
var
  ano, mes, dia, anoH, mesH, DiaH: word;
  data14ano: TDate;
  adocltfilhos: TAdoDataSet;
  str: string;

begin
  result := 0;
  DecodeDate(tdata, anoH, mesH, DiaH);

  adocltfilhos := TAdoDataSet.Create(self);
  str := 'SELECT * FROM CLTFILHO WHERE CODCAD = ''' + tcod + '''';
  adocltfilhos := AdoQueryLocal(adocltfilhos, dircampotrabalho, str);

  with adocltfilhos do
  begin
    if Active = false then
      Active := true;
    First;
    while not eof and (FieldbyName('CODCAD').asString = tcod) do
    begin
      if ((FieldbyName('DATA_CAD').isnull) or
        (FieldbyName('DATA_CAD').AsDateTime < tdata)) and
        (not FieldbyName('NASC').isnull) then
      begin
        DecodeDate(FieldbyName('NASC').AsDateTime, ano, mes, dia);
        ano := ano + 14;
        if (ano > anoH) then
          inc(result, 1)
        else if (ano = anoH) then
        begin
          if (trunc(tdata) <= trunc(strtodate('31/01/2002'))) and (mes > mesH)
          then
            inc(result, 1)
          else if (trunc(tdata) > trunc(strtodate('31/01/2002'))) and
            (mes >= mesH) then
            inc(result, 1);
        end;

      end;
      next;
    end;

  end;
  adocltfilhos.Destroy;

end;

function TAtualizaFolha.Atualiza_Adiant: Boolean;
var
  tperc, tvl: double;
  ndias_periodo, dias_uteis, i, j: integer;
  esta_em_ferias: Boolean;
  tponto: string;
  Vet_Horas, Vet_Salario: TCLTGleba;

  tdias, tsal, tdep, dias_trab, dia_real: double;
  tdemi: Boolean;
  tultAtual: TDateTime;
  adoDelete: TAdoCOmmand;
  // adocltcad:TAdoDAtaSet;
  // adocltAdiant:TAdoDAtaSet;
  str: string;
  AdoCommand: TAdoCOmmand;
  _maxid: longint;
  indcad: integer;
  strselecao: string;
begin

  strselecao := '';
  for i := 0 to ListaSelecao.Count - 1 do
  begin
    strselecao := strselecao + ' (TRAB = ''' + ListaSelecao[i] + ''') ';
    if i < (ListaSelecao.Count - 1) then
      strselecao := strselecao + ' OR ';

  end;
  if (strselecao <> '') then
    strselecao := ' AND ( ' + strselecao + ' ) ';

  // adocltcad:=TAdoDAtaSet.Create(self);
  Vet_Salario := TCLTGleba.Create;
  with Vet_Salario do
  begin
    Diarias := 0;
    Diarias_ADC := 0;
    HorasFe := 0;
    Horas50 := 0;
    DiariasN := 0;
    HorasFeN := 0;
    Horas50N := 0;

    Horas100 := 0;
    Horas_Efetivas := 0;
  end;

  dias_uteis := 0;
  for i := 0 to Campo_Mov.Count - 1 do
    dias_uteis := dias_uteis + TObjPonto(Campo_Mov[i]).NDias;

  if NaoGrave = false then
  begin

    adoDelete := TAdoCOmmand.Create(self);

    str := 'DELETE FROM CLTADIAN WHERE (MONTH(DATA) = ' +
      formatDateTime('mm', fim) + ') AND ' + ' (YEAR(DATA) = ' +
      formatDateTime('yyyy', fim) +
      ') AND ((TIPO = ''D'') OR (alltrim(TIPO) = '''')) ' + strselecao;

    result := true;
    adoDelete.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
      dircampotrabalho + ';';
    adoDelete.CommandText := str;
    try
      try
        adoDelete.Execute;
      except
        result := false;
      end;
    finally
      adoDelete.Destroy;
    end;
    if not result then
      exit;

  end;

  // if NaoGrave then
  // begin

  // str := 'SELECT * FROM CLTADIAN WHERE (MONTH(DATA) = ' +
  // formatDateTime('mm', fim) + ') AND ' + ' (YEAR(DATA) = ' +
  // formatDateTime('yyyy', fim) +
  // ') AND ((TIPO = ''D'') OR (alltrim(TIPO) = '''')) ' + strselecao;

  // end
  // else
  str := 'SELECT * FROM CLTADIAN WHERE (MONTH(DATA) = 99)';

  adocltfolhageral := AdoQuery_Desconectado(dircampotrabalho, str,
    adocltfolhageral);



  // Tende a evoluir para 15 dias

  ndias_periodo := round(UltimoDiaMes(fim) - inicio) + 1;

  tperc := ptRound((Perc_Adiant / ((dias_uteis / ndias_periodo) * 100)), 5);

  _maxid := MaxId(dircampotrabalho, 'SELECT MAX(ID) FROM CLTADIAN');

  for i := 0 to (ListaTRab.Count - 1) do
  begin
    IndTrab := i;
    if Em_Ferias(ListaTRab[IndTrab], fim) then
    begin
      continue;
    end;
    esta_em_ferias := false;
    tponto := '';
    with TObjTrab(ListaTRab.Objects[i]) do
      for j := 0 to Vet3.Count - 1 do
        with TObjVet3(Vet3[j]) do
          tponto := tponto + ponto;

    Vet_Horas := EsteMEsHoras;

    tdias := ptRound((Vet_Horas.Diarias / 8), 2);

    if (tdias <> 0) or (tponto <> '') or (Vet_Horas.HorasFe <> 0) or
      (Vet_Horas.Diarias_ADC <> 0) or (Vet_Horas.Horas50 <> 0) or
      (Vet_Horas.Horas100 <> 0) then
    begin
      tsal := 0;
      tdemi := false;
      tdep := 0;
      dias_trab := 0;
      indcad := ListaCad.IndexOf(ListaTRab.Strings[IndTrab]);
      if (indcad = -1) then
      begin
        continue;
      end;
      tsal := TObjCadast(ListaCad.Objects[indcad]).tsal;
      dias_trab := TObjCadast(ListaCad.Objects[indcad]).dias_trab;

      // para os nao demitidos
      dia_real := ptRound(tsal / ndias_periodo, 4);

      // calculo de horas extras simples (ou seja trabalho no domingo e feriados)

      with Vet_Salario do
      begin
        Diarias := 0;
        Diarias_ADC := 0;
        HorasFe := 0;
        Horas50 := 0;
        DiariasN := 0;
        HorasFeN := 0;
        Horas50N := 0;

        Horas100 := 0;
        Horas_Efetivas := 0;
      end;

      Vet_Salario.Diarias := ptRound(((Vet_Horas.Diarias / 8) * dia_real), 2);
      // horas normais

      if (Vet_Horas.Diarias_ADC > 0) then
      begin
        Vet_Salario.Diarias_ADC :=
          ptRound(((Vet_Horas.Diarias_ADC / 8) * dia_real), 2);

      end;
      if (Vet_Horas.GRATIF_ADC > 0) then
      begin
        Vet_Salario.Diarias_ADC := Vet_Salario.Diarias_ADC +
          Vet_Horas.GRATIF_ADC;
      end;

      Vet_Salario.Diarias := Vet_Salario.Diarias + Vet_Salario.Diarias_ADC;

      Vet_Salario.HorasFe := Domingo_HExtra(Vet_Horas.HorasFe, tsal);
      // horas em feriados
      Vet_Salario.Horas50 := Normal_HExtra(Vet_Horas.Horas50, tsal);
      // horas extra 50 %
      if (fim < strtodate('01/01/2012')) then
      begin
        Vet_Salario.Horas100 := Noturno_HExtra(Vet_Horas.Horas100, tsal);
        // horas extra 100 %
      end
      else
      begin
        if ((Vet_Horas.DiariasN + Vet_Horas.HorasFeN + Vet_Horas.Horas50N) > 0)
        then
        begin

          Vet_Salario.DiariasN :=
            ptRound(((Vet_Horas.DiariasN / 8) * dia_real), 2);
          // horas normais
          Vet_Salario.HorasFeN := Domingo_HExtra(Vet_Horas.HorasFeN, tsal);
          // horas em feriados
          Vet_Salario.Horas50N := Normal_HExtra(Vet_Horas.Horas50N, tsal);
          // caculo do adcional noturno                                          // horas extra 50 %
          Vet_Salario.Horas100 :=
            ptRound((Vet_Salario.DiariasN + Vet_Salario.HorasFeN +
            Vet_Salario.Horas50N) * 0.25, 2);
        end;
      end;

      tvl := Vet_Salario.Diarias + Vet_Salario.HorasFe + Vet_Salario.Horas50 +
        Vet_Salario.Horas100;

      try
        with adocltfolhageral do
        begin
          append;
          _maxid := _maxid + 1;
          FieldbyName('ID').AsInteger := _maxid;

          FieldbyName('TRAB').asString := ListaTRab.Strings[IndTrab];
          FieldbyName('DATA').AsDateTime := DataDigitada;
          FieldbyName('HX').asFloat := Vet_Horas.Diarias;
          FieldbyName('TIPO').asString := 'D';
          FieldbyName('CENTRO').asString :=
            TObjCadast(ListaCad.Objects[indcad]).gleba;
          FieldbyName('SETOR').asString :=
            copy(FieldbyName('CENTRO').asString, 1, 2);
          // osetores.SetorAtualData(FieldbyName('CENTRO').asString,datadigitada);
          FieldbyName('PONTO').asString := tponto;
          if ((dias_uteis > (Vet_Horas.Diarias / 8)) and (tperc > 1)) then
            FieldbyName('ADIANT').asFloat := ptRound((tvl * 0.92), 2)
          else
            FieldbyName('ADIANT').asFloat := ptRound((tvl * tperc), 2);
          post;
        end;
      except
        raise;
      end;
    end;
  end;
  if NaoGrave = false then
  begin
    AdoCommand := TAdoCOmmand.Create(self);
    AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
      dircampotrabalho + ';';

    with adocltfolhageral do
    begin
      First;
      while not eof do
      begin
        str := ConstruaInclusao(adocltfolhageral, 'CLTADIAN');
        AdoCommand.CommandText := str;
        try
          AdoCommand.Execute;
        except
          raise
        end;
        next;
      end;
    end;
  end;
end;

function TAtualizaFolha.ValoresFerias(ttrab: string; fim: TDateTime)
  : TObjFerias;
var
  adoferias: TAdoDataSet;
  str: string;
  diasnomes, diastotal: integer;
  fator, fator2, sobra, operador1, operador2: double;
begin
  result := TObjFerias.Create;
  adoferias := TAdoDataSet.Create(self);
  result.Ferias := false;
  result.Salcontrib := 0;
  result.INSS := 0;
  result.Prov_Ferias := 0;
  result.Prov_Decimo := 0;
  str := 'SELECT * FROM FERIAS WHERE COD = ''' + ttrab + ''' AND ' +
    '( (substr(dtos(GOZO_INI),1,6) = ''' + formatDateTime('yyyymm', fim) +
    ''') ' + ' OR  (substr(dtos(GOZO_FIM),1,6) = ''' + formatDateTime('yyyymm',
    fim) + ''') ) ';
  // if (ttrab = '8347') then
  // result.INSS := 0;
  adoferias := AdoQueryLocal(adoferias, dircampotrabalho, str);
  with adoferias do
  begin
    // if not Active then
    // Active := true;
    First;
    if not eof then
    begin
      result.Ferias := true;
      result.Salcontrib := FieldbyName('VLR').asFloat +
        FieldbyName('TERCVLR').asFloat;
      result.INSS := FieldbyName('INSS').asFloat;
      result.SALFAM := FieldbyName('SALFAM').asFloat;
      result.Prov_Ferias := FieldbyName('VLR').asFloat;
      result.Prov_Decimo := result.Prov_Ferias;
      {
        if (FormatDateTime('yyyymm', FieldbyName('GOZO_INI').AsDateTime)
        = FormatDateTime('yyyymm', dtData1.Date)) then
        diasnomes := DaysBetWeen(dtData1.Date, FieldbyName('GOZO_INI')
        .AsDateTime) + 1
        else
        diasnomes := DaysBetWeen(FieldbyName('GOZO_FIM').AsDateTime,
        primeirodiames(dtData1.Date)) + 1;

        diastotal := DaysBetWeen(FieldbyName('GOZO_FIM').AsDateTime,
        FieldbyName('GOZO_INI').AsDateTime) + 1;
        fator := diasnomes / diastotal;

        fator2 := (diastotal - diasnomes) / diastotal;

        tvlrferias := ptround(fator * FieldbyName('VlrFerias').AsFloat, 2);
        tvlrferias2 := ptround(fator2 * FieldbyName('VlrFerias')
        .AsFloat, 2);
        sobra := FieldbyName('VlrFerias').AsFloat -
        (tvlrferias + tvlrferias2);
        if (sobra <> 0.0) then
        begin
        if (fator > fator2) then
        begin
        tvlrferias := tvlrferias + sobra;
        sobra := 0;
        end;
        if (fator = fator2) then
        begin
        if (FormatDateTime('yyyymm', FieldbyName('GOZO_INI')
        .AsDateTime) = FormatDateTime('yyyymm', dtData1.Date))
        then
        tvlrferias := tvlrferias + sobra;
        sobra := 0;
        end;
        end;

      }

      // determine os dias de gozo
      // se as datas de iniciodegozo e fim de gozo coincidem não faça nada
      if formatDateTime('yyyymm', FieldbyName('GOZO_INI').AsDateTime) <>
        formatDateTime('yyyymm', FieldbyName('GOZO_FIM').AsDateTime) then
      begin
        diasnomes := 0;
        if formatDateTime('yyyymm', fim) = formatDateTime('yyyymm',
          FieldbyName('GOZO_INI').AsDateTime) then
          diasnomes := DaysBetWeen(fim, FieldbyName('GOZO_INI').AsDateTime) + 1
        else if formatDateTime('yyyymm', fim) = formatDateTime('yyyymm',
          FieldbyName('GOZO_FIM').AsDateTime) then
          diasnomes := DaysBetWeen(FieldbyName('GOZO_FIM').AsDateTime,
            PrimeiroDiaMes(fim)) + 1;
        diastotal := DaysBetWeen(FieldbyName('GOZO_FIM').AsDateTime,
          FieldbyName('GOZO_INI').AsDateTime) + 1;

        fator := diasnomes / diastotal;
        fator2 := (diastotal - diasnomes) / diastotal;

        sobra := 0;
        operador1 := ptRound(result.Salcontrib * fator, 2);
        operador2 := ptRound(result.Salcontrib * fator2, 2);
        sobra := result.Salcontrib - (operador1 + operador2);
        if (sobra <> 0.0) then
        begin
          if (fator > fator2) then
          begin
            operador1 := operador1 + sobra;
            sobra := 0;
          end;
          if (fator = fator2) then
          begin
            if (formatDateTime('yyyymm', FieldbyName('GOZO_INI').AsDateTime)
              = formatDateTime('yyyymm', fim)) then
              operador1 := operador1 + sobra;
            sobra := 0;
          end;
        end;
        result.Salcontrib := operador1;

        sobra := 0;
        operador1 := ptRound(result.INSS * fator, 2);
        operador2 := ptRound(result.INSS * fator2, 2);
        sobra := result.INSS - (operador1 + operador2);
        if (sobra <> 0.0) then
        begin
          if (fator > fator2) then
          begin
            operador1 := operador1 + sobra;
            sobra := 0;
          end;
          if (fator = fator2) then
          begin
            if (formatDateTime('yyyymm', FieldbyName('GOZO_INI').AsDateTime)
              = formatDateTime('yyyymm', fim)) then
              operador1 := operador1 + sobra;
            sobra := 0;
          end;
        end;
        result.INSS := operador1;

        sobra := 0;
        operador1 := ptRound(result.SALFAM * fator, 2);
        operador2 := ptRound(result.SALFAM * fator2, 2);
        sobra := result.SALFAM - (operador1 + operador2);
        if (sobra <> 0.0) then
        begin
          if (fator > fator2) then
          begin
            operador1 := operador1 + sobra;
            sobra := 0;
          end;
          if (fator = fator2) then
          begin
            if (formatDateTime('yyyymm', FieldbyName('GOZO_INI').AsDateTime)
              = formatDateTime('yyyymm', fim)) then
              operador1 := operador1 + sobra;
            sobra := 0;
          end;
        end;

        result.SALFAM := operador1;

        sobra := 0;
        operador1 := ptRound(result.Prov_Ferias * fator, 2);
        operador2 := ptRound(result.Prov_Ferias * fator2, 2);
        sobra := result.Prov_Ferias - (operador1 + operador2);
        if (sobra <> 0.0) then
        begin
          if (fator > fator2) then
          begin
            operador1 := operador1 + sobra;
            sobra := 0;
          end;
          if (fator = fator2) then
          begin
            if (formatDateTime('yyyymm', FieldbyName('GOZO_INI').AsDateTime)
              = formatDateTime('yyyymm', fim)) then
              operador1 := operador1 + sobra;
            sobra := 0;
          end;
        end;

        result.Prov_Ferias := operador1;
        result.Prov_Decimo := result.Prov_Ferias;

        // result.INSS := PtRound(result.inss * fator,2);
        // result.SALFAM := PtRound(result.salfam * fator,2);;
      end;

    end;
    // active := false;
  end;
  adoferias.Destroy;
end;

function TAtualizaFolha.Valor_FGts(salario: double; tdata: TDateTime): double;
begin
  result := fgts;
  if result <> 0 then
    result := ptTruncRound(((result / 100) * salario), 2);

end;

function TAtualizaFolha.Vlr_SalMensal(diariaGlobal, tsal: double): TCLTGleba;
var
  i, j: integer;
  CodGleba: TCLTGleba;
  oTrab: TObjTrab;
  oGleba: TObjGleba;
begin
  result := TCLTGleba.Create;
  with result do
  begin
    Diarias := 0;
    Horas50 := 0;
    Horas100 := 0;
    HorasFe := 0;
    DiariasN := 0;
    Horas50N := 0;
    HorasFeN := 0;

    Horas_Efetivas := 0;
    VlrDiaria := 0;
    Quant := 0;
  end;
  if IndTrab = -1 then
    exit;
  oTrab := TObjTrab(ListaTRab.Objects[IndTrab]);
  for j := 0 to oTrab.Vet2.Count - 1 do
  begin
    oGleba := TObjGleba(oTrab.Vet2.Objects[j]);
    for i := 0 to oGleba.semana.Count - 1 do
    begin
      CodGleba := TCLTGleba(oGleba.semana[i]);
      if CodGleba.VlrDiaria = 0 then
        CodGleba.VlrDiaria := diariaGlobal;
      result.Diarias := result.Diarias +
        ptRound(((CodGleba.Diarias / 8) * CodGleba.VlrDiaria), 2);
      result.HorasFe := result.HorasFe + Domingo_HExtra(CodGleba.HorasFe, tsal);
      result.Horas50 := result.Horas50 + Normal_HExtra(CodGleba.Horas50, tsal);
      if (self.fim < strtodate('01/01/2012')) then
      begin
        result.Horas100 := result.Horas100 +
          Noturno_HExtra(CodGleba.Horas100, tsal);
      end
      else
      begin
        if ((CodGleba.DiariasN + CodGleba.HorasFeN + CodGleba.Horas50N) > 0)
        then
        begin
          result.DiariasN := result.DiariasN +
            ptRound(((CodGleba.DiariasN / 8) * CodGleba.VlrDiaria), 2);
          result.HorasFeN := result.HorasFeN +
            Domingo_HExtra(CodGleba.HorasFeN, tsal);
          result.Horas50N := result.Horas50N +
            Normal_HExtra(CodGleba.Horas50N, tsal);
          result.Horas100 :=
            ptRound((result.DiariasN + result.HorasFeN + result.Horas50N)
            * 0.25, 2);
        end;
      end;
      result.Horas_Efetivas := result.Horas_Efetivas + CodGleba.Horas_Efetivas;
    end;
  end;

end;

function TAtualizaFolha.EsteMEsHoras: TCLTGleba;
var
  i, indgleba: integer;
  CodGleba: TCLTGleba;
  oTrab: TObjTrab;
  oGleba: TObjGleba;

begin
  result := TCLTGleba.Create;
  oGleba := nil;
  with result do
  begin
    Diarias := 0;
    Diarias_ADC := 0;
    Horas50 := 0;
    Horas100 := 0;
    HorasFe := 0;
    DiariasN := 0;
    Horas50N := 0;
    HorasFeN := 0;
    GRATIF_ADC := 0;
    Horas_Efetivas := 0;
    VlrDiaria := 0;
    Quant := 0;
  end;
  if IndTrab = -1 then
    exit;
  oTrab := TObjTrab(ListaTRab.Objects[IndTrab]);
  for indgleba := 0 to (oTrab.Vet2.Count - 1) do
  begin
    oGleba := TObjGleba(oTrab.Vet2.Objects[indgleba]);
    for i := 0 to oGleba.semana.Count - 1 do
    begin
      CodGleba := TCLTGleba(oGleba.semana[i]);
      result.Diarias := result.Diarias + CodGleba.Diarias;
      result.Diarias_ADC := result.Diarias_ADC + CodGleba.Diarias_ADC;
      result.GRATIF_ADC := result.GRATIF_ADC + CodGleba.GRATIF_ADC;
      result.HorasFe := result.HorasFe + CodGleba.HorasFe;
      result.Horas50 := result.Horas50 + CodGleba.Horas50;
      result.DiariasN := result.DiariasN + CodGleba.DiariasN;
      result.HorasFeN := result.HorasFeN + CodGleba.HorasFeN;
      result.Horas50N := result.Horas50N + CodGleba.Horas50N;

      result.Horas100 := result.Horas100 + CodGleba.Horas100;
      result.Horas_Efetivas := result.Horas_Efetivas + CodGleba.Horas_Efetivas;
    end;
  end;

end;

function TAtualizaFolha.EstaSemanaHoras(n: integer): TCLTGleba;
var
  i, j: integer;
  CodGleba: TCLTGleba;
  oTrab: TObjTrab;
  oGleba: TObjGleba;

begin
  result := TCLTGleba.Create;
  with result do
  begin
    Diarias := 0;
    Diarias_ADC := 0;
    GRATIF_ADC := 0;
    Horas50 := 0;
    Horas100 := 0;
    HorasFe := 0;
    DiariasN := 0;
    Horas50N := 0;
    HorasFeN := 0;

    Horas_Efetivas := 0;
    VlrDiaria := 0;
    Quant := 0;
  end;
  if IndTrab = -1 then
    exit;
  oTrab := TObjTrab(ListaTRab.Objects[IndTrab]);
  for j := 0 to oTrab.Vet2.Count - 1 do
  begin
    oGleba := TObjGleba(oTrab.Vet2.Objects[j]);
    if n > (oGleba.semana.Count - 1) then
      exit;
    CodGleba := TCLTGleba(oGleba.semana[n]);
    result.Diarias := result.Diarias + CodGleba.Diarias;
    result.Diarias_ADC := result.Diarias_ADC + CodGleba.Diarias_ADC;
    result.GRATIF_ADC := result.GRATIF_ADC + CodGleba.GRATIF_ADC;
    result.HorasFe := result.HorasFe + CodGleba.HorasFe;
    result.Horas50 := result.Horas50 + CodGleba.Horas50;
    result.DiariasN := result.DiariasN + CodGleba.DiariasN;
    result.HorasFeN := result.HorasFeN + CodGleba.HorasFeN;
    result.Horas50N := result.Horas50N + CodGleba.Horas50N;

    result.Horas100 := result.Horas100 + CodGleba.Horas100;
    result.Horas_Efetivas := result.Horas_Efetivas + CodGleba.Horas_Efetivas;
    result.VlrDiaria := CodGleba.VlrDiaria;
  end;

end;

function TAtualizaFolha.Domingo_HExtra(thoras, tsal: double): double;
begin
  if thoras = 0 then
    result := 0
  else
  begin
    if (self.inicio < strtodate('01/01/2012')) then
      result := ptRound((thoras * (tsal / 240)), 2)
    else
      result := ptRound((thoras * ((tsal / 220) * 2.0)), 2);
  end;
end;

function TAtualizaFolha.Normal_HExtra(thoras, tsal: double): double;
begin
  if thoras = 0 then
    result := 0
  else
    result := ptRound((thoras * ((tsal / 220) * 1.5)), 2);
end;

{ %ifdef MLSA }
function TAtualizaFolha.Noturno_HExtra(thoras, tsal: double): double;
begin
  if thoras = 0 then
    result := 0
  else
    result := ptRound((thoras * ((tsal / 220) * 2.25)), 2);
end;
{ %else }
{ function TAtualizaFolha.Noturno_HExtra(thoras,tsal:double):double;
  begin
  if thoras = 0 then
  result := 0
  else
  result := ptRound((thoras * ((tsal/220) * 2)),2);
  end;
  {%endif }

function TAtualizaFolha.Em_Ferias(tcod: string; tdata: TDateTime): Boolean;
var
  adoferias: TAdoDataSet;
  str: string;
begin
  adoferias := TAdoDataSet.Create(self);
  result := false;
  str := 'SELECT * FROM FERIAS WHERE COD = ''' + tcod + ''' AND ' +
    '(month(GOZO_INI) = ' + formatDateTime('mm', tdata) + ') AND ' +
    '(year(GOZO_INI) = ' + formatDateTime('yyyy', tdata) + ') ';
  adoferias := AdoQueryLocal(adoferias, dircampotrabalho, str);
  with adoferias do
  begin
    if Active = false then
      Active := true;
    if not eof then
      result := true;
  end;
  adoferias.Destroy;
end;

function TAtualizaFolha.Gera_Tarefa: Boolean;
var
  i, j, ind_centro, ind_tab: integer;
  cod_ponto, campo: string;
  // LOCAL  vet_Ndias := ||,
  fim_semana, inicio_semana: TDateTime;
  oPonto: TObjPonto;
  tactive, tindexName, ttipo_mov: String;
  bmark: TBookMark;
  oTarefa: TObjTarefa;
  oRegistro: TObjRegistro;
  oCentro: TObjCentro;
  CodGleba: TCLTGleba;
  oCodigo: TCLTCodigo;
  tvalor, thoras: double;
begin
  { ttipo_mov := 'E';
    ListaTarefa.clear;
    indTarefa := -1;
    CodGleba := TCLTGleba.Create;

    with dmTrab.tblCLTPonto do
    begin
    //  tactive := Active;
    // tindexName := Indexname;
    if active = false then active := true;
    bMark := GetBookMark;
    indexName := 'IP3';
    end;

    with dmTrab.tblRecibo do
    begin
    //  tactive := Active;
    // tindexName := Indexname;
    if active = false then active := true;
    bMark := GetBookMark;
    indexName := 'IR3';
    end;
    for i := 0 to campo_mov.Count - 1 do
    begin
    oPonto :=  TObjPOnto(campo_mov[i]);
    if (formatDateTime('yyyymm',oPOnto.semana) = formatDateTime('yyyymm',fim)) then
    begin
    ttipo_mov := 'E';
    with dmTrab.tblCLTPonto do
    begin
    setKey;
    FieldbyName('DATA').asDateTime := TObjPonto(Campo_mov[i]).semana;
    FieldbyName('TIPOMOV').asString := ttipo_mov;
    GotoNearest;
    while not eof and (FieldbyName('DATA').asDateTime = TObjPonto(Campo_mov[i]).semana) and
    (FieldbyName('TIPOMOV').asString  =  ttipo_mov)  do
    begin
    indTarefa := ListaTarefa.IndexOf(FieldbyName('TRAB').asString);
    if indTarefa = -1 then
    begin
    oTarefa := TObjTarefa.Create;
    with oTarefa do
    begin
    //Registros := TList.Create;
    Centros   := TStringList.Create;
    end;
    ListaTarefa.AddObject(FieldbyName('TRAB').asString,oTarefa);
    indTarefa := ListaTarefa.IndexOf(FieldbyName('TRAB').asString);
    end
    else
    oTarefa := TObjTarefa(ListaTarefa.Objects[indTarefa]);

    while not eof and (FieldbyName('DATA').asDateTime = TObjPonto(Campo_mov[i]).semana) and
    (FieldbyName('TIPOMOV').asString  =  ttipo_mov) and (FieldbyName('TRAB').asString = ListaTarefa[indTarefa])
    do begin
    if FieldbyName('VALOR').isNull then
    begin
    next;
    continue;
    end;
    oRegistro := TObjRegistro.Create;
    with oregistro do
    begin
    data := oPOnto.semana;
    VALOR := FieldbyName('VALOR').asFloat;
    FAZMOV := FieldbyName('FAZMOV').asString;
    NUM_MOD := FieldbyName('NUM_MOD').asString;
    CODSER := FieldbyName('CODSER').asString;
    BL :=  FieldbyName('BL').asString;
    Tipo := 'E';
    end;
    with oregistro do
    ind_centro := oTarefa.Centros.indexOf(tipo+fazmov+Bl+NUM_MOD+CODSER+
    formatDateTime('yyyymmdd',Data));

    if ind_centro = -1 then
    begin
    oCentro := TObjCentro.Create;
    with ocentro do
    begin
    registro := oRegistro;
    tot_valor := 0;
    Hist := '';
    tipo := oRegistro.Tipo;
    tot_diarias := 0;
    tot_horas := 0;
    tot_quant := 0;
    data := oregistro.data;
    Hist := Preencha_emp(oregistro,oCentro);
    end;
    with oregistro do
    oTarefa.Centros.AddObject(tipo+fazmov+Bl+NUM_MOD+CODSER+
    formatDateTime('yyyymmdd',Data),oCentro);
    with oregistro do
    ind_centro := oTarefa.Centros.indexOf(tipo+fazmov+Bl+NUM_MOD+CODSER+
    formatDateTime('yyyymmdd',Data));
    end
    else
    oCentro := TObjCentro(oTarefa.Centros.Objects[ind_centro]);
    with oCentro do
    begin
    tot_valor := tot_valor + FieldbyName('VALOR').asFloat;
    tot_quant := tot_quant + FieldbyName('QUANT').asFloat;
    end;
    oTarefa.Centros.Objects[ind_centro] := oCentro;
    next;
    end;
    ListaTarefa.Objects[indTarefa] := oTarefa ;
    end;
    end;
    with dmTrab.tblRecibo do
    begin
    setKey;
    FieldbyName('DATA').asDateTime := TObjPonto(Campo_mov[i]).semana;
    GotoNearest;
    while not eof and (FieldbyName('DATA').asDateTime = TObjPonto(Campo_mov[i]).semana) do
    begin
    indTarefa := ListaTarefa.IndexOf(FieldbyName('TRAB').asString);
    if indTarefa = -1 then
    begin
    oTarefa := TObjTarefa.Create;
    with oTarefa do
    begin
    //  Registros := TList.Create;
    Centros   := TStringList.Create;
    end;
    ListaTarefa.AddObject(FieldbyName('TRAB').asString,oTarefa);
    indTarefa := ListaTarefa.IndexOf(FieldbyName('TRAB').asString);
    end
    else
    oTarefa := TObjTarefa(ListaTarefa.Objects[indTarefa]);

    while not eof and (FieldbyName('DATA').asDateTime = TObjPonto(Campo_mov[i]).semana)
    and (FieldbyName('TRAB').asString = ListaTarefa[indTarefa])   do
    begin
    if (FieldbyName('TIPOMOV').asString  =  ttipo_mov) then //'E'
    begin
    if FieldbyName('VALOR').isNull then
    begin
    next;
    continue;
    end;
    oRegistro := TObjRegistro.Create;
    with oregistro do
    begin
    data := oPOnto.semana;
    VALOR := FieldbyName('VALOR').asFloat;
    FAZMOV := FieldbyName('FAZMOV').asString;
    NUM_MOD := FieldbyName('NUM_MOD').asString;
    CODSER := FieldbyName('CODSER').asString;
    BL :=  FieldbyName('BL').asString;
    Tipo := 'Q';
    end;
    // oTarefa.Registros.Add(oRegistro);
    with oregistro do
    ind_centro := oTarefa.Centros.indexOf(tipo+fazmov+Bl+NUM_MOD+CODSER+
    formatDateTime('yyyymmdd',Data));

    if ind_centro = -1 then
    begin
    oCentro := TObjCentro.Create;
    with ocentro do
    begin
    registro := oRegistro;
    tot_valor := 0;
    Hist := '';
    tipo := oRegistro.Tipo;
    tot_diarias := 0;
    tot_horas := 0;
    tot_quant := 0;
    data := oregistro.data;
    Hist := Preencha_emp(oregistro,oCentro);;
    end;
    with oregistro do
    oTarefa.Centros.AddObject(tipo+fazmov+Bl+NUM_MOD+CODSER+
    formatDateTime('yyyymmdd',Data),oCentro);
    with oregistro do
    ind_centro := oTarefa.Centros.indexOf(tipo+fazmov+Bl+NUM_MOD+CODSER+
    formatDateTime('yyyymmdd',Data));
    end
    else
    oCentro := TObjCentro(oTarefa.Centros.Objects[ind_centro]);
    with oCentro do
    begin
    tot_valor := tot_valor + FieldbyName('VALOR').asFloat;
    tot_quant := tot_quant + FieldbyName('QUANT').asFloat;
    end;
    oTarefa.Centros.Objects[ind_centro] := oCentro;
    next;
    end

    else
    begin

    with CodGleba do
    begin
    Diarias := 0;
    Horas50 := 0;
    Horas100 := 0;
    HorasFe := 0;
    DiariasN := 0;
    Horas50N := 0;
    HorasFeN := 0;

    Horas_Efetivas := 0;
    vlrdiaria := 0;
    quant := 0;
    end;
    if not FieldbyName('QUANT').isNull then
    CodGLeba.Quant := CodGLeba.Quant  + FieldbyName('QUANT').asFloat;

    if not (FieldbyName('DIARIA').asFloat = 0) then
    CodGLeba.VlrDiaria :=   FieldbyName('DIARIA').asFloat
    else
    begin
    CodGLeba.VlrDiaria := PegValorDiariaAvulso(FieldbyName('TRAB').asstring,FieldbyName('DATA').asDateTime);
    end;

    for j := oPonto.DiaInicial to oPonto.DiaFinal  do
    begin
    campo := 'DIA'+inttostr(j);
    if fieldbyName(campo).isnull then continue;
    ind_tab := TabCodigo.IndexOf(fieldbyName(campo).asString);
    if ind_tab = -1 then
    begin
    ShowMessage('Tabela de Codigo Incoerente :'+fieldbyName(campo).asString);
    continue;
    end;
    oCodigo := TCLTCodigo(TabCodigo.Objects[ind_tab]);

    if oCodigo.Diarias > 0 then
    begin
    CodGLeba.Diarias := CodGLeba.Diarias + oCodigo.Diarias;
    end;
    if oCodigo.Horas50 > 0 then
    begin
    CodGLeba.Horas50 := CodGLeba.Horas50 + oCodigo.Horas50;

    end;
    if oCodigo.Horas100 > 0 then
    begin
    CodGLeba.Horas100 := CodGLeba.Horas100 + oCodigo.Horas100;

    end;

    // HORAS EFETIVAMENTE TRABALHADAS
    if oCodigo.Horas_Efetivas > 0 then
    begin
    CodGLeba.Horas_Efetivas := CodGLeba.Horas_Efetivas + oCodigo.Horas_Efetivas;
    end;
    end;

    tvalor := ptROUND(((CodGleba.Diarias/8) * CodGleba.VlrDiaria),2);
    thoras := 0;
    if CodGleba.Horas50 <> 0 then
    begin
    thoras := ptROUND(( (CodGleba.Horas50 * (CodGleba.VlrDiaria/8)) * 1.5),2);
    tvalor := tvalor + thoras;
    end;

    oRegistro := TObjRegistro.Create;
    with oregistro do
    begin
    data := oPOnto.semana;
    VALOR := FieldbyName('VALOR').asFloat;
    FAZMOV := FieldbyName('FAZMOV').asString;
    NUM_MOD := FieldbyName('NUM_MOD').asString;
    CODSER := FieldbyName('CODSER').asString;
    BL :=  FieldbyName('BL').asString;
    Tipo := 'R';
    end;
    with oRegistro do
    ind_centro := oTarefa.Centros.indexOf(tipo+fazmov+Bl+NUM_MOD+CODSER+
    formatDateTime('yyyymmdd',Data));


    if ind_centro = -1 then
    begin
    oCentro := TObjCentro.Create;
    with ocentro do
    begin
    registro := oRegistro;
    tot_valor := 0;
    Hist := '';
    tipo := oRegistro.Tipo;
    tot_diarias := 0;
    tot_horas := 0;
    tot_quant := 0;
    data := oregistro.data;
    Hist := Preencha_emp(oregistro,oCentro);;
    end;
    with oregistro do
    oTarefa.Centros.AddObject(tipo+fazmov+Bl+NUM_MOD+CODSER+
    formatDateTime('yyyymmdd',Data),oCentro);
    with oregistro do
    ind_centro := oTarefa.Centros.indexOf(tipo+fazmov+Bl+NUM_MOD+CODSER+
    formatDateTime('yyyymmdd',Data));
    end
    else
    oCentro := TObjCentro(oTarefa.Centros.Objects[ind_centro]);
    with oCentro do
    begin
    tot_valor := tot_valor + tvalor;
    tot_quant := tot_quant + CodGleba.Quant;
    tot_diarias := tot_diarias + CodGleba.Diarias;
    tot_horas   := tot_horas + CodGleba.Horas50;
    end;
    oTarefa.Centros.Objects[ind_centro] := oCentro;
    next;

    end;

    end;

    ListaTarefa.Objects[indTarefa] := oTarefa ;
    end;
    end;
    end;

    end;



  }

end;

function TAtualizaFolha.Preencha_Emp(oRegistro: TObjRegistro;
  oCentro: TObjCentro): string;
// Mexido p/ Novo Formato em 06.08.2000
var
  tunid: string;
begin
  result := '';
  with oRegistro do
  begin
    if Tipo <> 'R' then
    begin
      // if (NUM_MOD = '') and (CODSER = '') then exit;
      if (CODSER = '') then
        exit;
      result := oservico.ServicoDesc(CODSER);
      if oCentro.tot_quant <> 0 then
        result := result + trim(FloattoStrF(oCentro.tot_quant, ffnumber, 8, 2))
          + ' ' + oservico.ServicoUnid(CODSER);
    end
    else if Tipo = 'R' then
    begin
      if oCentro.tot_diarias <> 0 then
        result := trim(FloattoStrF(oCentro.tot_diarias, ffnumber, 5, 2)) +
          'Jorns. ';
      if oCentro.tot_horas <> 0 then
        result := result + trim(FloattoStrF(oCentro.tot_horas, ffnumber, 5, 2))
          + ' H.Ext. ';
      if (CODSER <> '') then
        result := result + ' em ' + oservico.ServicoDesc(CODSER);

    end;
  end;
end;

function TAtualizaFolha.RetornaListaCad: Boolean;
var
  str: string;
  adocltcad: TAdoDataSet;
  adocltreaj: TAdoDataSet;
  adocltfilhos: TAdoDataSet;
  adoferias: TAdoDataSet;
  tdemi, emferias: Boolean;
  tsal, fator: double;
  dias_trab, ndepend, irdepend: integer;
  tultAtual: TDateTime;
  objcad: TObjCadast;
  anoH, mesH, DiaH: word;
  ano, mes, dia: word;
  adoIrDepend: TAdoDataSet;
  ret_admi, ret_demi: Boolean; // admitidos ou demitidos no periodo

  tperc_confianca, tperc_reaj: double;
  salmin_calc: double;

  residuo: double;
begin
  adoIrDepend := TAdoDataSet.Create(self);
  str := 'SELECT * FROM IRDEPEND,CLTCAD ' +
    'WHERE (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
    + '  (substr(dtos(cltcad.demi), 1, 6) => ''' + formatDateTime('yyyymm',
    inicio) + ''')) ' + ' AND (IRDEPEND.DATA <  CTOD(''' +
    formatDateTime('mm/dd/yyyy', fim) + ''')) ' + ' ORDER BY IRDEPEND.CODCAD ';
  adoIrDepend := AdoQueryLocal(adoIrDepend, dircampotrabalho, str);

  adoferias := TAdoDataSet.Create(self);
  str := 'SELECT COD,GOZO_INI  FROM FERIAS,CLTCAD  WHERE  ' +
    '(substr(dtos(GOZO_INI),1,6) = ''' + formatDateTime('yyyymm', fim) +
    ''') AND ' + ' FERIAS.COD = cltcad.codcad AND (FERIAS.COD <> '''') AND ' +
    ' (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
    + '  (substr(dtos(cltcad.demi), 1, 6) => ''' + formatDateTime('yyyymm',
    inicio) + ''')) ' + ' ORDER BY FERIAS.COD ';
  adoferias := AdoQueryLocal(adoferias, dircampotrabalho, str);

  DecodeDate(fim, anoH, mesH, DiaH);

  adocltfilhos := TAdoDataSet.Create(self);
  str := 'SELECT CLTFILHO.CODCAD,CLTFILHO.DATA_CAD,CLTFILHO.NASC FROM CLTFILHO,CLTCAD '
    + ' WHERE CLTFILHO.CODCAD = cltcad.codcad AND (CLTFILHO.CODCAD <> '''') AND '
    + ' (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
    + '  (substr(dtos(cltcad.demi), 1, 6) => ''' + formatDateTime('yyyymm',
    inicio) + ''')) ' + ' AND (CLTFILHO.DATA_CAD <  CTOD(''' +
    formatDateTime('mm/dd/yyyy', fim) + ''')) AND ' +
    ' (alltrim(dtos(CLTFILHO.NASC)) <> '''') ' + ' ORDER BY CLTFILHO.CODCAD ';
  adocltfilhos := AdoQueryLocal(adocltfilhos, dircampotrabalho, str);

  try
    adocltreaj := TAdoDataSet.Create(self);
    result := false;
    str := 'SELECT  CLTREAJ.*, cltcad.ult_atual, cltcad.salbase ' +
      ' FROM         REAJUSTE as CLTREAJ, cltcad ' +
      ' WHERE        CLTREAJ.trab = cltcad.codcad AND (CLTREAJ.trab <> '''') AND '
      + ' (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
      + '  (substr(dtos(cltcad.demi), 1, 6) => ''' + formatDateTime('yyyymm',
      inicio) + ''')) and ' + ' (CLTREAJ.data <=  CTOD(''' +
      formatDateTime('mm/dd/yyyy', fim) + ''')) ' +
      ' ORDER BY CLTREAJ.trab, CLTREAJ.data ';
    adocltreaj := AdoQueryLocal(adocltreaj, dircampotrabalho, str);

  except
    adocltreaj := TAdoDataSet.Create(self);
    result := false;
    str := 'SELECT  CLTREAJ.TRAB,CLTREAJ.DATA,CLTREAJ.REAJ as REAJ_CALC,0 as MIN_CALC,0 as RESIDUO,0 AS PERCCONF, cltcad.ult_atual, cltcad.salbase '
      + ' FROM         CLTREAJ, cltcad ' +
      ' WHERE        CLTREAJ.trab = cltcad.codcad AND (CLTREAJ.trab <> '''') AND '
      + ' (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
      + '  (substr(dtos(cltcad.demi), 1, 6) => ''' + formatDateTime('yyyymm',
      inicio) + ''')) and ' + ' (CLTREAJ.data <=  CTOD(''' +
      formatDateTime('mm/dd/yyyy', fim) + ''')) ' +
      ' ORDER BY CLTREAJ.trab, CLTREAJ.data ';
    adocltreaj := AdoQueryLocal(adocltreaj, dircampotrabalho, str);

  end;
  str := 'SELECT CODCAD,DEMI,SALBASE,ULT_ATUAL,GLECAD,ADMI FROM CLTCAD WHERE ' +
    ' (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
    + ' (substr(dtos(cltcad.demi), 1, 6) => ''' + formatDateTime('yyyymm',
    inicio) + ''') ) and ' + ' (CODCAD <> '''') order by codcad';
  adocltcad := TAdoDataSet.Create(self);
  adocltcad := AdoQueryLocal(adocltcad, dircampotrabalho, str);
  with adocltcad do
  begin
    if Active = false then
      Active := true;
    First;
    while not eof do
    begin
      if ListaSelecao.Count > 0 then
      begin
        if ListaSelecao.IndexOf(FieldbyName('CODCAD').asString) = -1 then
        begin
          next;
          continue;
        end;

      end;
      tdemi := false;
      if (FieldbyName('DEMI').AsDateTime <> strtodate('30/12/1899')) and
        (FieldbyName('DEMI').AsDateTime < inicio) then
        tdemi := true
      else

        if (FieldbyName('ADMI').AsDateTime > fim) then
      begin
        next;
        continue;
      end;

      // if (FieldbyName('CODCAD').asString = '8214') then
      // str := '';

      if not tdemi then
      begin
        dias_trab := 0;
        ret_demi := false;
        ret_admi := false;
        if ((FieldbyName('DEMI').AsDateTime <= fim) and
          (FieldbyName('DEMI').AsDateTime >= inicio)) then
        begin
          ret_demi := true;
          if (FieldbyName('ADMI').AsDateTime > inicio) then
          begin
            ret_admi := true;
            dias_trab := round(FieldbyName('DEMI').AsDateTime -
              FieldbyName('ADMI').AsDateTime) + 1
          end
          else
            dias_trab := round(FieldbyName('DEMI').AsDateTime - inicio) + 1;
        end
        else if (FieldbyName('ADMI').AsDateTime > inicio) then
        begin
          ret_admi := true;
          dias_trab := round((fim - FieldbyName('ADMI').AsDateTime)) + 1;
        end;

        tdemi := false;
        tsal := 0;
        ndepend := 0;
        emferias := false;
        irdepend := 0;
        if FieldbyName('ULT_ATUAL').isnull then
          tultAtual := FieldbyName('ADMI').AsDateTime
        else
          tultAtual := FieldbyName('ULT_ATUAL').AsDateTime;
        fator := FieldbyName('SALBASE').asFloat;

        if fator = 0 then
          fator := 1;
        adocltreaj.Filter := 'TRAB = ''' + FieldbyName('CODCAD')
          .asString + '''';
        adocltreaj.Filtered := true;
        if FieldbyName('CODCAD').asString = '8350' then
          tperc_confianca := 1;
        // alterado para o REAJUSTE.DBF

        tperc_confianca := 0;
        salmin_calc := 0;
        residuo := 0;
        while not adocltreaj.eof do
        begin
          tperc_confianca := adocltreaj.FieldbyName('PERCCONF').asFloat;
          if tperc_confianca < 0 then
            tperc_confianca := tperc_confianca * -1;

          tperc_reaj := adocltreaj.FieldbyName('REAJ_CALC').asFloat;
          tperc_reaj := tperc_reaj + tperc_confianca;

          fator := ptRound(fator * (1 + (tperc_reaj / 100)), 4);

          if (adocltreaj.FieldbyName('MIN_CALC').asFloat <> 0) then
            salmin_calc := adocltreaj.FieldbyName('MIN_CALC').asFloat;

          if (adocltreaj.FieldbyName('MIN_CALC').asFloat = 0) and
            (adocltreaj.FieldbyName('REAJ_CALC').asFloat = 0) and
            (adocltreaj.FieldbyName('PERCCONF').asFloat = 0) then
          begin
            salmin_calc := 0;
            residuo := 0;
          end;
          if (adocltreaj.FieldbyName('RESIDUO').asFloat <> 0) then
            residuo := adocltreaj.FieldbyName('RESIDUO').asFloat;

          adocltreaj.next;
        end;
        if (salmin_calc <> 0) then
          tsal := ptRound(fator * salmin_calc, 2)
        else
          tsal := ptRound(fator * SalMin, 2);
        tsal := tsal + residuo;

        adocltfilhos.Filter := 'CODCAD = ''' + FieldbyName('CODCAD')
          .asString + '''';
        adocltfilhos.Filtered := true;
        while not adocltfilhos.eof do
        begin
          DecodeDate(adocltfilhos.FieldbyName('NASC').AsDateTime, ano,
            mes, dia);
          ano := ano + 14;
          if (ano > anoH) then
            inc(ndepend, 1)
          else if (ano = anoH) then
          begin
            if (trunc(fim) <= trunc(strtodate('31/01/2002'))) and (mes > mesH)
            then
              inc(ndepend, 1)
            else if (trunc(fim) > trunc(strtodate('31/01/2002'))) and
              (mes >= mesH) then
              inc(ndepend, 1);
          end;
          adocltfilhos.next;
        end;
        adoferias.Filter := ' COD = ''' + FieldbyName('CODCAD').asString + '''';
        adoferias.Filtered := true;
        while not adoferias.eof do
        // and (adoferias.FieldByName('COD').AsString = FieldbyName('CODCAD').asString) do
        begin
          emferias := true;
          adoferias.next;
        end;
        adoIrDepend.Filter := ' CODCAD = ''' + FieldbyName('CODCAD')
          .asString + '''';
        adoIrDepend.Filtered := true;

        while not adoIrDepend.eof do
        // and (adoirdepend.FieldByName('CODCAD').AsString = FieldbyName('CODCAD').asString) do
        begin
          if (adoIrDepend.FieldbyName('DATA').AsDateTime <> 0) then
            irdepend := adoIrDepend.FieldbyName('NDEPEND').AsInteger;
          adoIrDepend.next;
        end;
        objcad := TObjCadast.Create;
        objcad.ret_demi := ret_demi;
        objcad.ret_admi := ret_admi;
        objcad.dias_trab := dias_trab;
        objcad.datademi := FieldbyName('DEMI').AsDateTime;
        objcad.dataadmi := FieldbyName('ADMI').AsDateTime;
        objcad.tsal := tsal;
        objcad.ndepend := ndepend;
        objcad.emferias := emferias;
        objcad.irdepend := irdepend;
        objcad.gleba := FieldbyName('GLECAD').asString;
        ListaCad.AddObject(FieldbyName('CODCAD').asString, objcad);
      end;
      next;
    end;

  end;
  adocltcad.Destroy;
  adocltreaj.Destroy;
  adocltfilhos.Destroy;
  adoferias.Destroy;
  adoIrDepend.Destroy;
  result := true;
end;

function TAtualizaFolha.COmpacteCLTFolha: Boolean;
begin
  { if Folhapack then
    begin
    with dmTRab.tblCLTFolha do
    begin
    if active = true then active := false;
    TRY
    exclusive := true;

    except
    if active = true then active := false;
    indexName := 'ICLOF1';
    active := true;
    exit;
    end;
    open;
    DBIPAckTable(dmTRab.tblCLTFolha.DBHandle,dmTRab.tblCLTFolha.Handle,nil,nil,true);
    Close;
    RemoveCDXByte(dmTRab.dbTrabalho.Directory,dmTRab.tblCLTFolha.TableName);

    CrieIndexDbTrabalho(dmTRab.tblCLTFolha);

    if active = true then active := false;
    indexName := 'ICLOF1';
    active := true;

    end;
    end;
  }
end;

function PegValorDiariaAvulso(ttrab: string; tdata: TDateTime): double;

begin
  result := 0;
  { with dmTRab.tblCLTAVULSO do
    begin
    if active = false then active := true;
    indexname := 'IAV1';  //
    SetKey;
    FieldbyName('CODCAD').asString := ttrab;
    if Gotokey then
    begin
    if FieldbyName('SALBASE').asFloat = 0 then
    result := ptround((Valor_SalMin(tdata)/30),2)
    else
    result := ptround( ((FieldbyName('SALBASE').asFloat * Valor_SalMin(tdata) )/30),2);

    end;
    end; }
end;

// Calc_inss (funcoes)

function TAtualizaFolha.CalcSalbase(tcod: string; tsalbase: double;
  tadmi, tdata: TDateTime): double;
var
  adocltreaj: TAdoDataSet;
  str: string;
  tperc_confianca, tperc_reaj: double;
  salmin_calc: double;
  residuo: double;
begin
  adocltreaj := TAdoDataSet.Create(self);
  result := tsalbase;
  { str := 'SELECT * FROM CLTREAJ WHERE TRAB = ''' + tcod + '''';
    adocltreaj := AdoQueryLocal(adocltreaj, dircampotrabalho, str);
    with adocltreaj do
    begin
    if Active = false then
    Active := true;
    while (not eof) do
    begin
    if (not FieldbyName('REAJ').isnull) then
    begin
    if (FieldbyName('DATA').AsDateTime <= tdata) then
    result := ptRound
    (result * (1 + (FieldbyName('REAJ').asFloat / 100)), 4);
    end;
    next;
    end;
    end;
    result := result * SalMin; }

  // alterado para o seguinte...
  tperc_confianca := 0;
  salmin_calc := 0;
  residuo := 0;
  str := 'SELECT * FROM REAJUSTE WHERE TRAB = ''' + tcod + ''' ORDER BY DATA';
  adocltreaj := AdoQueryLocal(adocltreaj, dircampotrabalho, str);
  with adocltreaj do
  begin
    if Active = false then
      Active := true;
    while (not eof) do
    begin

      if (FieldbyName('DATA').AsDateTime <= tdata) then
      begin
        tperc_confianca := adocltreaj.FieldbyName('PERCCONF').asFloat;
        if tperc_confianca < 0 then
          tperc_confianca := tperc_confianca * -1;

        tperc_reaj := adocltreaj.FieldbyName('REAJ_CALC').asFloat;
        tperc_reaj := tperc_reaj + tperc_confianca;
        result := ptRound(result * (1 + (tperc_reaj / 100)), 4);

        // result := ptRound(result * (1 + (FieldbyName('REAJ_CALC').asFloat /
        // 100)), 4);
        if (FieldbyName('MIN_CALC').asFloat <> 0) then
          salmin_calc := FieldbyName('MIN_CALC').asFloat;

        if (FieldbyName('MIN_CALC').asFloat = 0) and
          (FieldbyName('REAJ_CALC').asFloat = 0) and
          (FieldbyName('PERCCONF').asFloat = 0) then
        begin
          salmin_calc := 0;
          residuo := 0;
        end;

        if (FieldbyName('RESIDUO').asFloat <> 0) then
          residuo := FieldbyName('RESIDUO').asFloat;
        { tperc_confianca := FieldbyName('PERCCONF').asFloat;
          if tperc_confianca <> 0 then
          begin
          if tperc_confianca < 0 then
          begin
          tperc_confianca := tperc_confianca * -1;
          result := ptRound(result / (1 + (tperc_confianca / 100)), 4);
          end
          else
          result := ptRound((1 + (tperc_confianca / 100)) * result, 4);
          tperc_confianca := 0;
          end;
        }
      end;
      next;
    end;
  end;

  if (salmin_calc <> 0) then
    result := ptRound(result * salmin_calc, 2)
  else
    result := ptRound(result * SalMin, 2);

  result := result + residuo;

  adocltreaj.Destroy;
end;

{
  function CalcSalMin(tdata:TDateTime) : double;  // VAlor_SAlMin
  begin
  with dmTRab.tblTABSAL do
  begin
  result := 0;
  if Active = false then  Active := true;
  IndexName := 'ISAL1';
  IndexDefs.Update;
  SetKey;
  FieldbyName('DATA').AsDateTime := tdata;
  GotoNearest;
  while eof and not bof do
  Prior;
  if (formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime) > formatDateTime('yyyymm',tData) ) then
  while not bof  and (formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime) > formatDateTime('yyyymm',tData) ) do
  Prior;
  if Bof then
  ShowMessage('Informe Sal Minimo')
  else
  result := FieldbyName('VALOR').asFloat;
  end;

  end;
}
{ function CalcFgts(tdata:TDateTime) : double;  // VAlor_SAlMin
  begin
  with dmTRab.tblTABSAL do
  begin
  result := 0;
  if Active = false then  Active := true;
  IndexName := 'ISAL1';
  IndexDefs.Update;
  SetKey;
  FieldbyName('DATA').AsDateTime := tdata;
  GotoNearest;
  while eof and not bof do
  Prior;
  if (formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime) > formatDateTime('yyyymm',tData) ) then
  while not bof  and (formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime) > formatDateTime('yyyymm',tData) ) do
  Prior;
  if Bof then
  ShowMessage('Informe FGTS '+datetostr(tdata))
  else
  result := FieldbyName('FGTS').asFloat;
  end;

  end;
}

function TAtualizaFolha.TaxaInss(tdata: TDateTime; tvalor: double): double;
var
  tdataatual: TDateTime;
  tactive: Boolean;
begin
  result := 0;
  with adoTabInss do
  begin
    if Active = false then
      Active := true;
    First;
    while not eof and (formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)
      > formatDateTime('yyyymm', tdata)) do
      next;

    while ((not eof) and (result = 0) and (formatDateTime('yyyymm', tdata) >=
      formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime))) do
    begin
      if (FieldbyName('VALOR1').asFloat <= tvalor) and
        (FieldbyName('VALOR2').asFloat >= tvalor) then
        result := FieldbyName('TAXA').asFloat;
      next;
    end;
  end;
end;

{ procedure TAtualizaFolha.tblMovFinBeforePost(DataSet: TDataSet);
  var

  AdoCommand : TAdoCommand;
  _maxid:INTEGER;
  str : string;
  begin
  if (DataSet is TCustomAdoDataSet) then
  begin
  str := '';
  if DataSet.State in [dsInsert] then
  begin

  _maxid := MaxId(dircampotrabalho,'SELECT MAX(ID) FROM CLTFOLHA')+1;
  //Dataset.edit;
  Dataset.Fieldbyname('ID').AsInteger := _maxid;
  //Dataset.post;
  str  := ConstruaInclusao((dataSet as TCustomADODataSet),'CLTFOLHA');
  end
  else
  if DataSet.State in [dsEdit] then
  begin
  str  := ConstruaAlteracao((dataSet as TCustomADODataSet),'CLTFOLHA','ID');
  end;
  if str <>'' then
  begin
  AdoCommand := TAdoCommand.Create(self);
  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source ='+dircampotrabalho+';';
  AdoCommand.CommandText := str;
  try
  AdoCommand.Execute;
  except
  end;
  end;
  end;
  end;
}

function VerifiqueAnosIndez(admi, opcao: TDateTime): integer;
var
  aa, mm, dd: word;
  aa1, mm1, dd1: word;
begin
  result := 0;

  if (admi < strtodate('05/10/1988')) then
  begin
    if (opcao = 0) then
      opcao := strtodate('05/10/1988')
    else if (opcao > strtodate('05/10/1988')) then
      opcao := strtodate('05/10/1988');
  end;
  DecodeDate(admi, aa, mm, dd);

  DecodeDate(opcao, aa1, mm1, dd1);

  aa1 := ((aa1 - aa) * 12) + (mm1 - mm);

  if aa1 < 6 then
    exit;

  result := (aa1 div 12);
  if (aa1 mod 12) <= 6 then
  begin
    dd1 := dd1 - dd;
    if ((aa1 mod 12) = 6) and (dd1 > 0) then
      inc(result, 1);
  end
  else
    inc(result, 1);

end;

function TAtualizaFolha.Valor_DeduzIR(tdata: TDateTime): double;
begin
  result := 0;
  with adoTabIRDedu do
  begin
    if Active = false then
      Active := true;
    First;
    while not eof and (formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)
      > formatDateTime('yyyymm', tdata)) do
      next;
    if eof then
      ShowMessage('Informe DEDUCAO IR ' + datetostr(tdata))
    else
      result := FieldbyName('DEDUCAO').asFloat;
  end;

  //
end;

function TAtualizaFolha.PesqDeduzIR(tcod: string; tdata: TDateTime): double;
var
  i: integer;
begin
  //
  result := 0;
  i := ListaCad.IndexOf(tcod);
  if (i > -1) then
  begin
    result := Pesquise_IRDep(tcod, tdata);
    if result <> 0 then
      result := ptRound(result * Valor_DeduzIR(tdata), 2);
  end;

end;

function TAtualizaFolha.CalcIRF(tcod: string; tdata: TDateTime;
  tvalor, tinss: double): double;
var
  // tdataatual : TDateTime;
  pesquise_depend: Boolean;
  irded: double;
begin
  result := 0;
  tvalor := tvalor - tinss;
  pesquise_depend := false;
  irded := 0;
  with adoTabIR do
  begin
    if Active = false then
      Active := true;
    First;
    while not eof and (formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)
      > formatDateTime('yyyymm', tdata)) do
      next;
    if not eof then
    begin
      // tdataatual := FieldbyName('DATA').asDateTime;
      while ((not eof) and (result = 0) and (formatDateTime('yyyymm', tdata) >=
        formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime))) do
      begin
        if (FieldbyName('BASE1').asFloat <= tvalor) and
          (FieldbyName('BASE2').asFloat >= tvalor) and
          (FieldbyName('ALIQ').asFloat = 0) then
        begin
          result := -1;
          continue;
        end;
        if not pesquise_depend then
        begin
          irded := PesqDeduzIR(tcod, tdata);
          tvalor := tvalor - irded;
          pesquise_depend := true;
        end;
        if (FieldbyName('BASE1').asFloat <= tvalor) and
          (FieldbyName('BASE2').asFloat >= tvalor) then
        begin
          result := ((FieldbyName('ALIQ').asFloat / 100) * tvalor) -
            FieldbyName('DEDUZIR').asFloat;
        end;

        next;
      end;
      if result = -1 then
        result := 0;
      // active := tactive;
      if (result <> 0) and (formatDateTime('yyyymm', tdata) > '200203') then
      begin
        result := ptTruncRound(result, 2);
      end;
    end;
  end;
end;

function TAtualizaFolha.CalcInss(tdata: TDateTime; tvalor: double): double;
var
  datasai: TDateTime;
  // tactive : boolean;
  valormax, taxamax: double;
begin
  result := 0;
  with adoTabInss do
  begin
    if Active = false then
      Active := true;
    First;
    while not eof and (formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)
      > formatDateTime('yyyymm', tdata)) do
      next;
    datasai := FieldbyName('DATA').AsDateTime;
    // encontrada a data de menor nivel possiciona no registro 1. dessa data
    // tdataatual := FieldbyName('DATA').asDateTime;

    valormax := 0;
    taxamax := 0;
    while ((not eof) and (result = 0) and (formatDateTime('yyyymm', tdata) >=
      formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)) and
      (datasai = FieldbyName('DATA').AsDateTime)) do
    begin
      if (FieldbyName('VALOR1').asFloat <= tvalor) and
        (FieldbyName('VALOR2').asFloat >= tvalor) then
      begin
        result := ((FieldbyName('TAXA').asFloat / 100) * tvalor);
      end
      else
      begin
        if (FieldbyName('TAXA').asFloat > taxamax) then
        begin
          valormax := FieldbyName('VALOR2').asFloat;
          taxamax := FieldbyName('TAXA').asFloat;
        end;
      end;
      next;
    end;
    if (result = 0) and (tvalor > valormax) then
    begin
      result := ((taxamax / 100) * valormax);
    end;
    // no INSS quando alcanÇar

    if (result <> 0) and (formatDateTime('yyyymm', tdata) > '200203') then
    begin
      result := ptTruncRound(result, 2);
    end;
  end;
end;

function TAtualizaFolha.Calc_SalFAm(tdata: TDateTime; tvalor: double;
  depend: integer): double;
// var
// tdataatual : TDateTime;
begin
  result := 0;
  with adoTabSalFam do
  begin
    if Active = false then
      Active := true;
    First;
    while not eof and (formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)
      > formatDateTime('yyyymm', tdata)) do
      next;

    while (not eof) and (result = 0) and
      (formatDateTime('yyyymm', tdata) >= formatDateTime('yyyymm',
      FieldbyName('DATA').AsDateTime)) do
    begin
      if (FieldbyName('VALOR1').asFloat <= tvalor) and
        (FieldbyName('VALOR2').asFloat >= tvalor) then
        result := ptRound((FieldbyName('SALFAM').asFloat * depend), 2);
      next;
    end;
  end;
end;

{ function MudeFormato_DOS_Windows:Boolean;
  var
  oTable : TTable;
  begin
  result := true;
  oTable := dmTRab.tblCLTPonto;
  with oTable do
  begin
  Active := true;
  First;
  while not eof do
  begin
  if (Fieldbyname('TipoMOv').asString = 'D') or
  (Fieldbyname('TipoMOv').asString = 'R') then
  begin
  if Fieldbyname('SEMANA').isNull then
  begin
  next;
  continue;
  end;
  try
  edit;
  FieldByName('DIARIA').asFloat := checkStrtofloat(copy(FieldbyName('SEMANA').asString,4,7));
  FieldByName('DIA1').asString := copy(FieldbyName('SEMANA').asString,11,2);
  FieldByName('DIA2').asString := copy(FieldbyName('SEMANA').asString,13,2);
  FieldByName('DIA3').asString := copy(FieldbyName('SEMANA').asString,15,2);
  FieldByName('DIA4').asString := copy(FieldbyName('SEMANA').asString,17,2);
  FieldByName('DIA5').asString := copy(FieldbyName('SEMANA').asString,19,2);
  FieldByName('DIA6').asString := copy(FieldbyName('SEMANA').asString,21,2);
  FieldByName('DIA7').asString := copy(FieldbyName('SEMANA').asString,23,2);
  post;
  finally
  end;
  end;
  next;
  end;
  active := false;
  end;
  oTable := dmTRab.tblRecibo;
  with oTable do
  begin
  Active := true;
  First;
  while not eof do
  begin
  if (Fieldbyname('TipoMOv').asString = 'D') or
  (Fieldbyname('TipoMOv').asString = 'R') then
  begin
  if Fieldbyname('SEMANA').isNull then
  begin
  next;
  continue;
  end;
  try
  edit;
  FieldByName('DIARIA').asFloat := checkStrtofloat(copy(FieldbyName('SEMANA').asString,4,7));
  FieldByName('DIA1').asString := copy(FieldbyName('SEMANA').asString,11,2);
  FieldByName('DIA2').asString := copy(FieldbyName('SEMANA').asString,13,2);
  FieldByName('DIA3').asString := copy(FieldbyName('SEMANA').asString,15,2);
  FieldByName('DIA4').asString := copy(FieldbyName('SEMANA').asString,17,2);
  FieldByName('DIA5').asString := copy(FieldbyName('SEMANA').asString,19,2);
  FieldByName('DIA6').asString := copy(FieldbyName('SEMANA').asString,21,2);
  FieldByName('DIA7').asString := copy(FieldbyName('SEMANA').asString,23,2);
  post;
  finally
  end;
  end;
  next;
  end;
  active := false;
  end;
  end;

  function CompacteCLTADIANT:boolean;
  begin
  with dmTRab.tblCLTAdiant do
  begin
  if active = true then active := false;
  TRY
  exclusive := true;

  except
  ShowMessage('Não foi possivel abrir exclusivo. Não Reindexado!');
  if active = true then active := false;
  indexName := 'ICADI1';
  active := true;
  exit;
  end;
  open;
  DBIPAckTable(dmTRab.tblCLTAdiant.DBHandle,dmTRab.tblCLTAdiant.Handle,nil,nil,true);
  Close;
  RemoveCDXByte(dmTRab.dbTrabalho.Directory,dmTRab.tblCLTAdiant.TableName);

  CrieIndexDbTrabalho(dmTRab.tblCLTAdiant);


  if active = true then active := false;
  indexName := 'ICADI1';
  active := true;

  end;

  end;

  function CompacteCLTFOLHA:boolean;
  begin
  with dmTRab.tblCLTFolha do
  begin
  if active = true then active := false;
  TRY

  exclusive := true;

  except
  ShowMessage('Não foi possivel abrir exclusivo. Não Reindexado!');
  if active = true then active := false;
  indexName := 'ICLOF1';
  active := true;
  exit;
  end;
  open;
  DBIPAckTable(dmTRab.tblCLTFolha.DBHandle,dmTRab.tblCLTFolha.Handle,nil,nil,true);
  Close;
  RemoveCDXByte(dmTRab.dbTrabalho.Directory,dmTRab.tblCLTFolha.TableName);

  CrieIndexDbTrabalho(dmTRab.tblCLTFolha);


  if active = true then active := false;
  indexName := 'ICLOF1';
  active := true;

  end;

  end;
}

function TAtualizaFolha.FaltasInJustificadas(inicio, fim: TDateTime;
  ttrab: string): integer;
var
  // oquery : TQuery;
  // ano, mes, dia: word;

  // indice_inicio, indice_fim: integer;
  // i, ind_mes, j: integer;
  // mmaainicio, mmaafim: string;
  adofolha: TAdoDataSet;
  str: string;
begin
  result := 0;
  adofolha := TAdoDataSet.Create(nil);
  str := 'SELECT SUM(FALTAS) as totfaltas FROM CLTFOLHA WHERE (TRAB = ''' +
    ttrab + ''') AND ' + '(SUBSTR(DTOS(DATA),1,6) <= ''' +
    formatDateTime('yyyymm', fim) + ''' ) ' +
    ' AND (SUBSTR(DTOS(DATA),1,6) >= ''' + formatDateTime('yyyymm',
    inicio) + ''' )';

  adofolha := AdoQueryLocal(adofolha, dircampotrabalho, str);
  result := adofolha.FieldbyName('TOTFALTAS').AsInteger;
  adofolha.Destroy;
end;

function PegCodigoPOnto(i_Inicio, i_fim: integer;
  tponto, tcodigo: string): integer;
var
  de, ate: integer;
begin
  result := 0;
  if trim(tponto) = '' then
    exit;
  if i_Inicio = 0 then
    de := 1
  else
    de := i_Inicio;
  if i_fim = 0 then
    ate := length(tponto) - 1
  else
    ate := i_fim;

  while de < ate do
  begin
    if (copy(tponto, de, 2) = tcodigo) then
      inc(result, 1);
    de := de + 2;
  end;

end;

{ Períodos Proporcionais na Rescisão Contratual


  Férias proporcionais Até 05 faltas De 06 a14 faltas De 15 a 23 faltas De 24 a 32 faltas
  01/12                            2,5 dias 2 dias 1,5 dias 1 dia
  02/12 5 dias 4 dias 3 dias 2 dias
  03/12 7,5 dias 6 dias 4,5 dias 3 dias
  04/12 10 dias 8 dias 6 dias 4 dias
  05/12 12,5 dias 10 dias 7,5 dias 5 dias
  06/12              15 dias 12 dias 9 dias 6 dias
  07/12 17,5 dias 14 dias 10,5 dias 7 dias
  08/12 20 dias 16 dias 12 dias 8 dias
  09/12 22,5 dias 18 dias 13,5 dias 9 dias
  10/12 25 dias 20 dias 15 dias 10 dias
  11/12 27,5 dias 22 dias 16,5 dias 11 dias
  12/12                              30 dias 24 dias 18 dias 12 dias

  Acima de 32 faltas o empregado perde o direito a férias

}

function DireitoFerias_Faltas(nfaltas: integer): integer;
begin
  result := 30;
  if nfaltas <= 5 then
    exit;

  if nfaltas <= 14 then
  begin
    result := 24;
    exit;
  end;

  if nfaltas <= 23 then
  begin
    result := 18;
    exit;
  end;
  if nfaltas <= 32 then
    result := 12
  else
    result := 0;
  {
    Número de faltas Número de dias  férias que o empregado terá direito
    Até 05 faltas no período 30 dias corridos de férias
    De 06 a 14 faltas no período 24 dias corridos de férias
    De 15 a 23 faltas no período 18 dias corridos de férias
    De 24 a 32 faltas no período 12 dias corridos de férias
    Acima de 32 faltas no período O empregado perde o direito à férias

  }

end;

function DtaPagQuinzena(tdata: TDateTime): TDateTime;
var
  tret: Boolean;
  nper: integer;
begin
  tret := false;
  nper := 0;
  while not tret do
  begin
    if DayofWeek(tdata - nper) = 6 then
    begin
      result := tdata - nper;
      tret := true;
    end
    else if DayofWeek(tdata + nper) = 6 then
    begin
      result := tdata + nper;
      tret := true;
    end;
    inc(nper, 1);
  end;
end;

function TAtualizaFolha.CodificaDatas(tdata: TDateTime): Boolean;
var
  ano, mes, dia: word;
begin
  DecodeDate(tdata, ano, mes, dia);
  inicio := ENCodeDate(ano, mes, 1);

  fim := UltimoDiaMes(tdata);
  // DataDigitada := tdata;

end;

function TAtualizaFolha.TesteAdiantamento(inicio, fim: TDate): Boolean;
var
  adoadiantteste: TAdoDataSet;
  tlit, str: string;
begin
  adoadiantteste := TAdoDataSet.Create(self);
  tlit := '';
  result := true;
  str := 'select data, sum(adiant) totadiant from cltadian WHERE DATA BETWEEN '
    + ' CTOD(''' + formatDateTime('mm/dd/yyyy', inicio) + ''') AND  ' +
    'CTOD(''' + formatDateTime('mm/dd/yyyy', fim) + ''') GROUP BY DATA ';
  adoadiantteste := AdoQueryLocal(adoadiantteste, dircampotrabalho, str);
  with adoadiantteste do
  begin
    if not Active then
      Active := true;
    First;
    while not eof do
    begin
      tlit := tlit + ' Adiantamento já Lançado:' + FieldbyName('data').asString
        + ' R$' + floattostr(FieldbyName('totadiant').asFloat);
      next;
    end;
  end;
  if tlit <> '' then
  begin
    result := true;
    if MessageDlg(tlit + '. Refaz Lançamentos?', mtConfirmation,
      [mbOK, mbCancel], 0) <> mrOk then
      result := false;
  end;
  adoadiantteste.Destroy;
end;

{ function TAtualizaFolha.Acesso(tipo: string):boolean;
  begin
  oAreas.cliente := tipo;
  oModelo.cliente := tipo;
  oServico.cliente := tipo;
  oCaixas.cliente := tipo;
  oSetores.cliente := tipo;
  result := true;
  end;
}
{ TObjCadast }

constructor TObjCadast.Create;
begin
  inherited;
  self.dias_trab := 0;
  self.tsal := 0;
  self.tdemi := false;
  self.gleba := '';
  self.ndepend := 0;
  self.emferias := false;
  self.irdepend := 0;
end;

destructor TObjCadast.Destroy;
begin

  inherited;
end;

end.
