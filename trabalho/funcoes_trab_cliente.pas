unit funcoes_trab_cliente;

interface

uses
  Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, AdoInt, AdoDb, DB, DBXJSON, funcoes_server, classes_uti, // funcoes,
  metodoexposto, funcoes_trab_servidor, funcoes_uti_API,
  funcoes_uti, System.DateUtils, Class_Thread, funcoes; //
// , funcoes,  DBFuncoes; funcoes_uti,

//
type

  TobjSepareDOM_FER = class(TObject)
    vlr_dom: double;
    horas_dom: double;
    vlr_fer: double;
    horas_fer: double;
    constructor create;
  end;

  TFerias = class(TObject)
    VALOR: double;
    FGTS: double;
    INSS: double;
    EDUC: double;
    TERC: double;
    SALFAM: double;
    dataaquis: TDateTime;
    prop: boolean;
  end;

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

  TobjBookMark = class(TObject)
    bmark: TBookMark;
  end;

  TCLTCodigo = Class(TObject)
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

  TDiaCodigo = Class(TObject)
    VetCod: array of string;
    Diarias: currency;
    Horas_Extra: currency;
    DiariasN: currency;
    Horas_ExtraN: currency;
    Horas_FEN: currency;
    Horas_FE: currency;
    Diarias_ADC: currency;
    GRATIF_ADC: currency;
    constructor create;
  end;

  TCLTGleba = Class(TObject)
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

  TObjFI = class(TObject)
    FI: integer;
    Doenca: integer;
    FE: integer;
  end;

  TObjTrab = class(TObject)
    Vet3: TList;
    Vet7: TObjFI;
    Vet2: TStrings;
  end;

  TObjTarefa = class(TObject)
    Centros: TStrings;
    // Registros : TList;
  end;

  TObjRegistro = class(TObject)
    data: TDateTime;
    VALOR: double;
    FAZMOV: string;
    NUM_MOD: string;
    CODSER: string;
    BL: string;
    Tipo: string;
  end;

  TObjCentro = class(TObject)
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

  TObjVet3 = class(TObject)
    Dados: TList;
    ponto: string;

  end;

  TObjGleba = class(TObject)
    FAZMOV: string;
    BL: string;
    NUM_MOD: string;
    CODSER: string;
    semana: TList;
    // CodGleba : TCLTGleba;
  end;

  TObjFerias = class(TObject)
    Ferias: boolean;
    Salcontrib: double;
    INSS: double;
    SALFAM: double;
  end;

  // gratificação por atividade especial
  TCLTGratif = Class(TObject)
    NUM_MOD: string;
    CODSER: string;
    setor: string;
    perc_diaria: double;
    vlr_real: double;
    dta_ini: TDateTime;
    dta_fim: TDateTime;
  end;

  TInssProg = class(Tobject)
     taxa: double;
     difsalario: double;
  end;




  TAtualizaFolha_Cliente = class(TComponent)

    oModelo: TClassModelo;
    oservico: TClassServico;
    ListaTRab: TStrings;
    ListaTarefa: TStrings;
    Campo_Mov: TList;

  private
    // adocltfolhageral :TAdoDataSet;
    adoTabSal: TAdoDataSet;
    adoTabInss: TAdoDataSet;
    adoTabSalFam: TAdoDataSet;
    adoTabIRDedu: TAdoDataSet;
    adoTabIR: TAdoDataSet;
    adocltponto: TAdoDataSet;
    // adoTabSEFIP: TAdoDataSet;
    // IndTrab, IndTarefa : integer;
    // FolhaPack : boolean;
    adodataset: TAdoDataSet;
  public
     adoCLTREAJ: TAdoDataSet;

    adoSEFIP: TAdoDataSet;
    Tipo: string;
    TABCODIGo: TStringList;
    TABGratif: TStringList;
    diretoriobase: string;
    dircampotrabalho: string;
    direscritorestoque: string;
    // ocltpontothread: TCltPOntoThread;
    inicio, fim, DataDigitada: TDateTime;
    Perc_Adiant: double;
    SalMin, FGTS: double;
    constructor create(AOwner: TComponent); override;
    destructor Destroy; override;
    function Gera_Arquivo(): boolean;
    function Enche_TabCodigo: TStringList;
    function Enche_TabGratif: TStringList;

    function ValoresFerias(ttrab: string; fim: TDateTime): TObjFerias;
    function Valor_FGts(salario: double; tdata: TDateTime): double;

    function Em_Ferias(tcod: string; tdata: TDateTime): boolean;
    function TesteAdiantamento(inicio, fim: TDate): boolean;
    function VlrAdiantDecimo(tinicio, tfim: TDateTime; ttrab: string): double;

    // function Descubra_Salbase(tcod: string; tsalbase: double;
    // tUlt_Atual, tdata2: TDateTime): double;
    function Valor_SalMin(tdata: TDateTime): double;
    function Valor_TaxaFgts(tdata: TDateTime): double;
    function Pesquise_Dep(tcod: string; tdata: TDateTime): integer;
    function Pesquise_IRDep(tcod: string; tdata: TDateTime): integer;
    function PesqDeduzIR(tcod: string; tdata: TDateTime): double;
    function Valor_DeduzIR(tdata: TDateTime): double;
    function CalcSalbase(tcod: string; tsalbase: double;
      tadmi, tdata: TDateTime): double;
    function PercConfSalbase(tcod: string; tsalbase: double;
      tadmi, tdata: TDateTime): double;

    function ReCalcSalbaseGrave(tcod: string; tsalbase: double;
      tadmi, tdata: TDateTime): double;

    function TaxaInss(tdata: TDateTime; tvalor: double): double;
    function Calc_SalFAm(tdata: TDateTime; tvalor: double;
      depend: integer): double;

    function CalcInss(tdata: TDateTime; tvalor: double): double;
    function CalcInssProgressivo(tdata: TDateTime; tvalor: double): double;




    function Calcule_HorasNoturna(tinicio, tfim: TDateTime; tcod: string)
      : TDiaCodigo;

    function CalcIRF(tcod: string; tdata: TDateTime;
      tvalor, tinss: double): double;
    function PegSalarioContribui(tcod: string; tdata: TDateTime;
      tsal, tinss: double): TFerias;
    function VerifiqueAnosIndez(admi, opcao: TDateTime): integer;
    function CalcSalMedio(tcod: string; tinicio, tfim: TDateTime;
      tsalmin: double): double;
    function NovaDataAquis(tcod: string; tadmi, tatual: TDateTime): TDateTime;

    function PassivoNovaDataAquis(tcod: string; tadmi, tatual: TDateTime)
      : TDateTime;

    function NPeridoDecimo(tinicio, tfim: TDateTime; ttrab: string): integer;

    function Domingo_HExtra(thoras, tsal: double): double;

    function Normal_HExtra(thoras, tsal: double): double;

    function Noturno_HExtra(thoras, tsal: double): double;

    function AtiveCltPonto(inicio, fim: TDateTime): boolean;
    // TCltPOntoThread;

    function Calcule_NPeriodosDecimo(tinicio, tfim: TDateTime; tcod: string)
      : TAdoDataSet;

    function FaltasInJustificadas(inicio, fim: TDateTime;
      ttrab: string): integer;
    function OldFaltasInJustificadas(inicio, fim: TDateTime;
      ttrab: string): integer;

    function Algoritmo_NovaDataAquisicao(tdataaquis: TDateTime; tcod: string;
      tatual: TDateTime): TDateTime;

    function TabelaPeriodosAfastados(tdata1, tdata2: TDateTime; tcod: string)
      : TAdoDataSet;

    function TabelaPeriodosAfastadosExtendida(tdata1, tdata2: TDateTime;
      tcod: string): TAdoDataSet;

    function Calcule_NDiasGozodeFeriasnoPeriodo(tinicio, tfim: TDateTime;
      tcod: string): integer;

    function NovaDataDemiAviso(tinicio, tfim: TDateTime): TDateTime;

    function DiasdeAviso(tinicio, tfim: TDateTime): TDateTime;

    function NPeridoDecimoAviso(tinicio, tfim: TDateTime;
      ttrab: string): integer;

    function SepareDomFer(vlr: double; tcod: string; tinicio, tfim: TDate)
      : TobjSepareDOM_FER;

    // function SepareDomFer(vlr:double;ponto:string):TobjSepareDOM_Fer;

    // pesquisa o valor das ferias pagas em determinado mes
    function PesquiseFerias(tdata: TDate): TAdoDataSet;

  end;

function DiadoPonto(tdata: TDateTime; tconst: string): TDate;
function DiaFinaldoPonto(tdata: TDateTime; tconst: string): TDate;
function DiadaSemana(tdata: TDateTime): string;

function Peg_Ponto_LongoPeriodo(tdata, tdata2: TDateTime): TList;

// function PegValorDiariaAvulso(ttrab:string;tdata:TDateTime):double;

function VerifiqueAnosIndez(admi, opcao: TDateTime): integer;

// function PegCodigoPOnto(i_Inicio,i_fim:integer;tponto,tcodigo:string):integer;
function DireitoFerias_Faltas(nfaltas: integer): integer;

function DtaPagQuinzena(tdata: TDateTime): TDateTime;

function UmAnoAMais(tdata: TDateTime): TDateTime;
function UmAnoAMenos(tdata: TDateTime): TDateTime;

function Calcule_VlrFeriasnoPeriodoGozo(tinicio, tfim: TDateTime; tcod: string)
  : TAdoDataSet;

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

uses u_dmadofinan;

{
  function TdmAdoFinan.RunThread(SqlParam:TStrings;oListAdoData:Tlist;oSqlString:TStrings;ouddiretorio:TStrings): TFinanThread;
  var
  CalcThread : TFinanThread;
  begin
  CalcThread := TFinanThread.Create(true);
  CalcThread.FreeOnTerminate := true;
  CalcThread.Sql_Params := SqlPAram;
  CalcThread.ListaAdoDataSet := oListAdoData;
  CalcThread.SQLString := oSQLString;
  CalcThread.ud_diretorio := ouddiretorio;
  CalcThread.Priority := tpNormal;//Priority;
  //CalcThread.TicksLabel := lbl;
  //CalcThread.OnTerminate := ThreadTerminated;
  CalcThread.Resume;

  Result := CalcThread;
  end;


}

constructor TAtualizaFolha_Cliente.create(AOwner: TComponent);
begin
  inherited create(AOwner);
  Tipo := '';
  SalMin := 0;
  FGTS := 0;
  TABCODIGo := TStringList.create;
  TABGratif := nil;
  ListaTRab := TStringList.create;
  ListaTarefa := TStringList.create;
  Campo_Mov := nil;
  Perc_Adiant := 40; // percentual do adiantamento
  oModelo := TClassModelo.create(self);
  oservico := TClassServico.create(self);
  oModelo.cliente := 'C';
  oservico.cliente := 'C';
  // adocltfolhageral := TAdoDataSet.create(self);
  adodataset := TAdoDataSet.create(self);
  adoTabSal := TAdoDataSet.create(self);
  adoTabInss := TAdoDataSet.create(self);
  adoTabSalFam := TAdoDataSet.create(self);
  adoTabIRDedu := TAdoDataSet.create(self);
  adoTabIR := TAdoDataSet.create(self);
  adoCLTREAJ := TAdoDataSet.create(self);
  adocltponto := TAdoDataSet.create(self);
  adoSEFIP := TAdoDataSet.create(self); // referido no décimo
  // adoTabSEFIP := TAdoDataSet.Create(self);
  // ocltpontothread := TFinanThread.Create;
end;

destructor TAtualizaFolha_Cliente.Destroy;
begin
  if TABCODIGo <> nil then
    TABCODIGo.Destroy;
  if TABGratif <> nil then
    TABGratif.Destroy;

  if Campo_Mov <> nil then
    Campo_Mov.Destroy;
  ListaTRab.Destroy;
  ListaTarefa.Destroy;
  oModelo.Destroy;
  oservico.Destroy;
  // adocltfolhageral.Destroy;
  { if (ocltpontothread <> nil) then
    begin
    if (not ocltpontothread.Finished) then
    begin
    ocltpontothread.Terminate;
    while not ocltpontothread.Finished do
    sleep(100);
    end;
    end; }
  adodataset.Destroy;
  adoTabSal.Destroy;
  adoTabInss.Destroy;
  adoTabSalFam.Destroy;
  adoTabIRDedu.Destroy;
  adoTabIR.Destroy;
  adocltponto.Destroy;
  adoSEFIP.Destroy;
  // adoTabSEFIP.Destroy;
  inherited;
end;

{
  function TAtualizaFolha_Cliente.Descubra_Salbase(tcod: string; tsalbase: double;
  tUlt_Atual, tdata2: TDateTime): double;
  var
  // adodataset : TAdoDataSet;
  str: string;
  begin
  result := tsalbase;
  if result = 0 then
  result := 1;

  str := 'SELECT TRAB,DATA,REAJ FROM CLTREAJ WHERE (TRAB = ''' + tcod +
  ''') order by data';
  // adodataset := TAdoDataSet.Create(self);
  adodataset := DevolveQuery(str, dircampotrabalho, '', adodataset);
  with adodataset do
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
  end;
}
// duplicado com calcSalmin
function TAtualizaFolha_Cliente.Valor_TaxaFgts(tdata: TDateTime): double;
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

function TAtualizaFolha_Cliente.VerifiqueAnosIndez(admi,
  opcao: TDateTime): integer;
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
  decodedate(admi, aa, mm, dd);

  decodedate(opcao, aa1, mm1, dd1);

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

function TAtualizaFolha_Cliente.VlrAdiantDecimo(tinicio, tfim: TDateTime;
  ttrab: string): double;
var
  adoDecimo: TAdoDataSet;
  str: string;
  // aa,mm,dd:word;
begin
  result := 0;
  adoDecimo := TAdoDataSet.create(self);

  { // decodedate(tfim,aa,mm,dd);
    // if ((mm = 12) and (dd > 20)) then
    // begin
    str := 'Select  SUM(VLR) as tsaL FROM CLTDECIM ' + ' WHERE  (TIPO <> ''A'') AND (COD = ''' +
    ttrab + ''') AND ' + ' (substr(dtos(data), 1, 6) >= ''' +
    formatDateTime('yyyymm', tinicio) + ''') ' +
    ' AND (substr(dtos(data), 1, 6) <= ''' + formatDateTime('yyyymm',
    ultimodiames(tfim)) + ''') ';
    end
    else
    begin }
  str := 'Select  SUM(VLR) as tsaL FROM CLTDECIM ' +
    ' WHERE  (TIPO = ''A'') AND (COD = ''' + ttrab + ''') AND ' +
    ' (substr(dtos(data), 1, 6) >= ''' + formatDateTime('yyyymm', tinicio) +
    ''') ' + ' AND (substr(dtos(data), 1, 6) <= ''' + formatDateTime('yyyymm',
    ultimodiames(tfim)) + ''') ';
  // end;
  // }
  adoDecimo := DevolveQuery(str, dircampotrabalho, '', adoDecimo);
  with adoDecimo do
  begin
    if not eof and (not FieldbyName('tsal').isnull) then
      result := FieldbyName('tsal').asFloat;
  end;
  adoDecimo.Destroy;

end;

function TAtualizaFolha_Cliente.Valor_SalMin(tdata: TDateTime): double;
begin
  result := 0;
  with adoTabSal do
  begin
    // if Active = false then  Active := true;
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
    result := result + 1;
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

function TAtualizaFolha_Cliente.Enche_TabCodigo: TStringList;
var
  oCodigo: TCLTCodigo;

  str: string;
begin
  str := 'SELECT * FROM CLTCODIG';
  adodataset := DevolveQuery(str, dircampotrabalho, '', adodataset);
  TABCODIGo := TStringList.create;
  TABCODIGo.Clear;
  result := TStringList.create;
  result.Clear;
  with adodataset do
  begin
    Active := true;
    First;
    while not eof do
    begin
      if FieldbyName('INDCOD').isnull then
      begin
        next;
        continue;
      end;
      oCodigo := TCLTCodigo.create;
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
    Active := false;
  end;

end;

function TAtualizaFolha_Cliente.Enche_TabGratif: TStringList;
var
  oCodigo: TCLTGratif;
  adodataset: TAdoDataSet;
  tsetor, str: string;
begin
  result := TStringList.create;
  result.Clear;

  str := 'SELECT * FROM GRATIF WHERE ' + '(DTA_INI <= CTOD(''' +
    formatDateTime('mm/dd/yyyy', inicio) + ''') ) ' + '( (DTA_FIM > CTOD(''' +
    formatDateTime('mm/dd/yyyy', fim) + ''') ) or  ' + '( DTA_FIM is null ) ) ';
  adodataset := DevolveQuery(str, dircampotrabalho, '', adodataset);

  try
    with adodataset do
    begin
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
        oCodigo := TCLTGratif.create;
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
      Active := false;
      Destroy;
    end;
  except
    raise;
  end;

end;

function TAtualizaFolha_Cliente.Gera_Arquivo(): boolean;
// var
// ListaCodigo: TStrings;
// arraycodigos : TJsonArray;
begin

  try
    direscritorestoque := '\' + diretoriobase + '\DADOS';
    dircampotrabalho := '\' + diretoriobase + '\DADOS';

    try
      oModelo.Execute(dircampotrabalho);
    except
      ShowMessage('Erro Modelo 676');
    end;
    oservico.Execute(dircampotrabalho);

    adoTabSal := DevolveQuery
      ('SELECT  data, valor, fgts FROM TABSAL WHERE (valor <> 0) ORDER BY DATA DESC',
      dircampotrabalho, '', adoTabSal);
    adoTabInss := DevolveQuery
      ('SELECT data, faixa, valor1, valor2, taxa FROM TABINSS  ORDER BY DATA DESC,faixa ',
      dircampotrabalho, '', adoTabInss);
    adoTabIR := DevolveQuery
      ('SELECT  data, faixa, base1, base2, aliq, deduzir FROM TABIR  ORDER BY DATA DESC,faixa',
      dircampotrabalho, '', adoTabIR);
    adoTabIRDedu := DevolveQuery('SELECT * FROM IRDEDU ORDER BY DATA DESC',
      dircampotrabalho, '', adoTabIRDedu);
    adoTabSalFam := DevolveQuery
      ('SELECT data, faixa, valor1, valor2, salfam FROM SALFAM ORDER BY DATA DESC,faixa',
      dircampotrabalho, '', adoTabSalFam);
    // str := '';
    { adoCLTREAJ := DevolveQuery
      ('SELECT * FROM CLTREAJ  order by data', dircampotrabalho,
      '', adoCLTREAJ); }

    try
      adoCLTREAJ := DevolveQuery
        ('SELECT * FROM REAJUSTE AS CLTREAJ  order by data', dircampotrabalho,
        '', adoCLTREAJ);
    except
      adoCLTREAJ := DevolveQuery('SELECT * FROM CLTREAJ  order by data',
        dircampotrabalho, '', adoCLTREAJ);
    end;

    { adoTabSEFIP := DevolveQuery
      ('SELECT  obssefip.id, obssefip.cod, obssefip.data, obssefip.tpsefip, obssefip.entsaisefi, obssefip.obs, tabsefip.tipo, '
      + ' obssefip.data_sai,obssefip.num_prev  FROM            obssefip, tabsefip '
      + ' WHERE        obssefip.tpsefip = tabsefip.cod ' +
      ' ORDER BY obssefip.cod, obssefip.data DESC', dmadofinan.PATH_TRABALHO,
      '', adoTabSEFIP);
    }
    {
    }

    result := true;
  except
    result := false;
  end;

  // salmin := Valor_SalMin(fim);
  // fgts :=  Valor_TaxaFgts(fim);

end;

function TAtualizaFolha_Cliente.NovaDataAquis(tcod: string;
  tadmi, tatual: TDateTime): TDateTime;
var
  adoFerias: TAdoDataSet;
  str: string;
  i: integer;
begin

  result := tadmi - 1;
  i := dmadofinan.AtualizaQueries.IndexOf('FERIAS');
  if TAtualizaQueries(dmadofinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(dmadofinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(dmadofinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(COD = ''' + tcod + ''') AND ' + ' (AQUIS_INI >= #' +
      formatDateTime('dd/mm/yyyy', tadmi) + '#) ';
    Filtered := true;

    // if RecordCount > 0 then
    // begin
    while (not eof) do
    begin
      result := FieldbyName('AQUIS_FIM').AsDateTime;
      next;
    end;
    // defina a data de vencimento da férias mais antiga e não paga
    // end;
    result := UmAnoAMais(result + 1) - 1;
    Filtered := false;
  end;

  dmadofinan.AtualQuery('OBSSEFIP');
  // if (adoTabSEFIP.Recordset = nil) then
  // self.Gera_Arquivo;

  dmadofinan.QrSEFIP.Filter := '(cod = ''' + tcod + ''') ';
  dmadofinan.QrSEFIP.Filtered := true;
  if dmadofinan.QrSEFIP.RecordCount > 0 then
  begin
    // algoritmo do código que determina nova data aquis
    // e dias de desconto das férias....
    result := Algoritmo_NovaDataAquisicao(result, tcod, tatual);

  end;
  dmadofinan.QrSEFIP.Filtered := false;

  // adoFerias.Destroy;
end;

function TAtualizaFolha_Cliente.PassivoNovaDataAquis(tcod: string;
  tadmi, tatual: TDateTime): TDateTime;
var
  adoFerias: TAdoDataSet;
  str: string;
  i: integer;
begin

  result := tadmi - 1;
  i := dmadofinan.AtualizaQueries.IndexOf('FERIAS');
  if TAtualizaQueries(dmadofinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(dmadofinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(dmadofinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(COD = ''' + tcod + ''') AND ' + ' (AQUIS_INI >= #' +
      formatDateTime('dd/mm/yyyy', tadmi) + '#) ';
    Filtered := true;

    // if RecordCount > 0 then
    // begin
    while (not eof) do
    begin
      if (FieldbyName('DATA').AsDateTime > tatual) then
      begin
        next;
        continue;
      end;

      result := FieldbyName('AQUIS_FIM').AsDateTime;
      next;
    end;
    // defina a data de vencimento da férias mais antiga e não paga
    // end;
    result := UmAnoAMais(result + 1) - 1;
    Filtered := false;
  end;

  dmadofinan.AtualQuery('OBSSEFIP');
  // if (adoTabSEFIP.Recordset = nil) then
  // self.Gera_Arquivo;

  dmadofinan.QrSEFIP.Filter := '(cod = ''' + tcod + ''') ';
  dmadofinan.QrSEFIP.Filtered := true;
  if dmadofinan.QrSEFIP.RecordCount > 0 then
  begin
    // algoritmo do código que determina nova data aquis
    // e dias de desconto das férias....
    result := Algoritmo_NovaDataAquisicao(result, tcod, tatual);

  end;
  dmadofinan.QrSEFIP.Filtered := false;

  // adoFerias.Destroy;
end;

function TAtualizaFolha_Cliente.NovaDataDemiAviso(tinicio, tfim: TDateTime)
  : TDateTime;
var
  ano, mes, dia, ano2, mes2, dia2: word;
  Dias: integer;
begin
  result := tfim;
  decodedate(tfim, ano2, mes2, dia2);
  decodedate(tinicio, ano, mes, dia);
  Dias := ano2 - ano;
  if Dias = 0 then
    exit;
  if mes2 < mes then
    Dias := Dias - 1
  else if (mes2 = mes) then
  begin
    if Dias < dia then
      Dias := Dias - 1;
  end;

  Dias := (Dias * 3) + 30;
  if Dias > 90 then
    Dias := 90;
  result := tfim + Dias;

end;

function TAtualizaFolha_Cliente.DiasdeAviso(tinicio, tfim: TDateTime)
  : TDateTime;
var
  ano, mes, dia, ano2, mes2, dia2: word;
  Dias: integer;
begin
  result := 30;
  decodedate(tfim, ano2, mes2, dia2);
  decodedate(tinicio, ano, mes, dia);
  Dias := ano2 - ano;
  if Dias = 0 then
    exit;

  if mes2 < mes then
    Dias := Dias - 1
  else if (mes2 = mes) then
  begin
    if Dias < dia then
      Dias := Dias - 1;
  end;

  Dias := (Dias * 3) + 30;
  if Dias > 90 then
    Dias := 90;
  result := Dias;

end;
{
function TAtualizaFolha_Cliente.NPeridoDecimo(tinicio, tfim: TDateTime;
  ttrab: string): integer;
var
  nper: integer;
  ano, mes, dia, ano2, mes2, dia2: word;
  numerodias: double;
  tinicioAno, tproxima, tmesanterior: TDateTime;
  adocltfolha: TAdoDataSet;
  MeioMes: integer;
  str: string;
begin
  result := 0;
  if ttrab = '' then
    exit;

  nper := 0;

  decodedate(tfim, ano, mes, dia);

  if mes = 2 then
    MeioMes := 14
  else
    MeioMes := 15;

  tinicioAno := EncodeDate(ano, 01, 01);
  // Determinação do inicio do perído aquisitivo

  if tinicio > tinicioAno then
  begin
    decodedate(tinicio, ano, mes, dia);
    decodedate(ultimodiames(tinicio), ano2, mes, dia2);

    if ((dia2 - dia) + 1) < 15 then
    begin
      if mes > 11 then
      begin
        mes := 1;
        inc(ano, 1);
      end
      else
        inc(mes, 1);

      tproxima := EncodeDate(ano, mes, 01);
    end
    else
      tproxima := tinicio;
  end
  else
    tproxima := tinicioAno;

  // Determinação do fIM do perído aquisitivo (QUE PODERÁ ser a data da demissão)
  decodedate(tfim, ano, mes, dia);
  if dia < MeioMes then
  begin
    DEC(mes, 1);
    if mes < 1 then
    begin
      mes := 12;
      DEC(ano, 1);
    end;
    tfim := ultimodiames(EncodeDate(ano, mes, 01));
  end;

  adocltfolha := TAdoDataSet.create(self);
  // adoFerias := TAdoDataSet.Create(self);
  str := 'Select DATA, SUM(HX)/8 as tdias FROM NOVACLTFOLHA as CLTFOLHA ' +
    ' WHERE        (CLTFOLHA.trab = ''' + ttrab + ''') AND ' +
    ' (substr(dtos(CLTFOLHA.data), 1, 6) >= ''' + formatDateTime('yyyymm',
    tproxima) + ''') ' + ' AND (substr(dtos(CLTFOLHA.data), 1, 6) <= ''' +
    formatDateTime('yyyymm', ultimodiames(tfim)) + ''') ' + ' GROUP BY DATA ' +
    ' ORDER BY DATA ';

  adocltfolha := DevolveQuery(str, dircampotrabalho, '', adocltfolha);

  // while (ultimodiames(tproxima) <= tfim) do
  while (tproxima <= tfim) do
  begin
    numerodias := -1;
    decodedate(tproxima, ano, mes, dia);
    if mes = 2 then
      MeioMes := 14
    else
      MeioMes := 15;

    with adocltfolha do
    begin
      while (not eof) and (not FieldbyName('DATA').isnull) do
      begin
        if (formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime) <>
          formatDateTime('yyyymm', tproxima)) then
        begin
          next;
          continue;
        end;
        if (not FieldbyName('tdias').isnull) then
          numerodias := FieldbyName('tdias').asFloat
        else
          numerodias := 0;
        break;
      end;
    end;
    if numerodias > (MeioMes - 1) then
      inc(nper, 1)
    else if numerodias = -1 then
      inc(nper, 1) // não existe folha
    else
    begin
      // VERIFICA SE O TRABALHADOR  NÃO ESTÁ NA FOLHA PORQUE ESTÁ EM GOZO DE FERIAS
      dmadofinan.AtualQuery('FERIAS');
      dmadofinan.qrFerias.Filter := '(COD = ''' + ttrab + ''') AND ' +
        ' (GOZO_INI >= #' + formatDateTime('dd/mm/yyyy',
        PrimeiroDiaMes(tproxima)) + '#) ' + ' AND (GOZO_INI <= #' +
        formatDateTime('dd/mm/yyyy', ultimodiames(tproxima)) + '#) ';
      dmadofinan.qrFerias.Filtered := true;

      with dmadofinan.qrFerias do
      begin
        while not(eof = true) do
        begin
          tinicioAno := FieldbyName('GOZO_INI').AsDateTime;
          while (tinicioAno <= ultimodiames(tproxima)) and
            (tinicioAno <= FieldbyName('GOZO_FIM').AsDateTime) do
          begin
            tinicioAno := tinicioAno + 1;
            numerodias := numerodias + 1;
          end;
          break;
        end;
        dmadofinan.qrFerias.Filtered := false;
      end;
      if (numerodias = 0) then
      begin

        decodedate(tproxima, ano, mes, dia);
        DEC(mes, 1);
        if mes < 1 then
        begin
          mes := 12;
          DEC(ano, 1);
        end;
        tmesanterior := EncodeDate(ano, mes, 1);
        dmadofinan.qrFerias.Filter := '(COD = ''' + ttrab + ''') AND ' +
          ' (GOZO_INI >= #' + formatDateTime('dd/mm/yyyy',
          PrimeiroDiaMes(tmesanterior)) + '#) ' + ' AND (GOZO_INI <= #' +
          formatDateTime('dd/mm/yyyy', ultimodiames(tmesanterior)) + '#) ';
        dmadofinan.qrFerias.Filtered := true;

        with dmadofinan.qrFerias do
        begin
          while not(eof = true) do
          begin
            tinicioAno := FieldbyName('GOZO_INI').AsDateTime;
            while (tinicioAno <= ultimodiames(tmesanterior)) and
              (tinicioAno <= FieldbyName('GOZO_FIM').AsDateTime) do
            begin
              tinicioAno := tinicioAno + 1;
            end;
            while (tinicioAno <= ultimodiames(tproxima)) and
              (tinicioAno <= FieldbyName('GOZO_FIM').AsDateTime) do
            begin
              tinicioAno := tinicioAno + 1;
              numerodias := numerodias + 1;
            end;
            break;
          end;
          dmadofinan.qrFerias.Filtered := false;
        end;
      end;

      if numerodias > (MeioMes - 1) then
        inc(nper, 1)
    end;

    decodedate(tproxima, ano, mes, dia);
    inc(mes, 1);
    if mes > 12 then
    begin
      mes := 1;
      inc(ano, 1);
    end;
    tproxima := EncodeDate(ano, mes, 01);
  end;

  result := nper;
  adocltfolha.Destroy;
  // adoFerias.Destroy;
end;
 }


function TAtualizaFolha_Cliente.NPeridoDecimo(tinicio, tfim: TDateTime;
  ttrab: string): integer;
var
  nper: integer;
  ano, mes, dia, ano2, mes2, dia2: word;
  numerodias, diasferias: double;
  tinicioAno, tproxima, tmesanterior: TDateTime;
  adocltfolha: TAdoDataSet;
  MeioMes: integer;
  str: string;
begin
  result := 0;
  if ttrab = '' then
    exit;

  nper := 0;

  decodedate(tfim, ano, mes, dia);

  if mes = 2 then
    MeioMes := 14
  else
    MeioMes := 15;

  tinicioAno := EncodeDate(ano, 01, 01);
  // Determinação do inicio do perído aquisitivo

  if tinicio > tinicioAno then
  begin
    decodedate(tinicio, ano, mes, dia);
    decodedate(ultimodiames(tinicio), ano2, mes, dia2);

    if ((dia2 - dia) + 1) < 15 then
    begin
      if mes > 11 then
      begin
        mes := 1;
        inc(ano, 1);
      end
      else
        inc(mes, 1);

      tproxima := EncodeDate(ano, mes, 01);
    end
    else
      tproxima := tinicio;
  end
  else
    tproxima := tinicioAno;

  // Determinação do fIM do perído aquisitivo (QUE PODERÁ ser a data da demissão)
  decodedate(tfim, ano, mes, dia);
  if dia < MeioMes then
  begin
    DEC(mes, 1);
    if mes < 1 then
    begin
      mes := 12;
      DEC(ano, 1);
    end;
    tfim := ultimodiames(EncodeDate(ano, mes, 01));
  end;

  adocltfolha := TAdoDataSet.create(self);
  // adoFerias := TAdoDataSet.Create(self);
  str := 'Select DATA, SUM(HX)/8 as tdias FROM NOVACLTFOLHA as CLTFOLHA ' +
    ' WHERE        (CLTFOLHA.trab = ''' + ttrab + ''') AND ' +
    ' (substr(dtos(CLTFOLHA.data), 1, 6) >= ''' + formatDateTime('yyyymm',
    tproxima) + ''') ' + ' AND (substr(dtos(CLTFOLHA.data), 1, 6) <= ''' +
    formatDateTime('yyyymm', ultimodiames(tfim)) + ''') ' + ' GROUP BY DATA ' +
    ' ORDER BY DATA ';


str :=  'SELECT DATA , tdias,'
+'iif(((YEAR(GOZO_FIM) = YEAR(sal.DATA)) and  (MONTH(GOZO_FIM) = MONTH(sal.DATA)) and (MONTH(GOZO_FIM) <> MONTH(GOZO_INI))), fer.dias_fim,'
+'iif(((YEAR(GOZO_FIM) = YEAR(sal.DATA)) and  '
+'(MONTH(GOZO_FIM) = MONTH(sal.DATA))), fer.dias_ini,0)) dias_ferias '
+ ' FROM (Select DATA, SUM(HX)/8 as tdias FROM NOVACLTFOLHA as CLTFOLHA  WHERE '
+'(CLTFOLHA.trab = ''' + ttrab + ''') AND '
+' (substring(dbo.dtos(CLTFOLHA.data), 1, 6) >= ''' + formatDateTime('yyyymm',
    tproxima) + ''') ' + '  AND (substring(dbo.dtos(CLTFOLHA.data), 1, 6) <= '''+
    formatDateTime('yyyymm', ultimodiames(tfim)) + ''') ' + '  GROUP BY DATA '
+') sal LEFT JOIN ( '
+' SELECT COD, GOZO_INI,GOZO_FIM,IIF(DIAS=0,dias_ini,DIAS) DIAS_INI , DIAS_FIM '
+' FROM (Select COD,GOZO_INI,GOZO_FIM '
+ ',IIF(substring(dbo.dtos(GOZO_INI), 1, 6) = substring(dbo.dtos(GOZO_FIM), 1, 6), '
+ ' DateDiff(day,GOZO_INI,GOZO_FIM)+ 1,0)  dias '
+',IIF(substring(dbo.dtos(GOZO_INI), 1, 6) <> substring(dbo.dtos(GOZO_FIM), 1, 6),'
+' DateDiff(day,GOZO_INI,  EOMONTH(GOZO_INI)) + 1,0)  dias_ini '
+',IIF(substring(dbo.dtos(GOZO_INI), 1, 6) <> substring(dbo.dtos(GOZO_FIM), 1, 6), '
+'DateDiff(day, DATEFROMPARTS(YEAR(GOZO_FIM), MONTH(GOZO_FIM),1), GOZO_FIM) + 1,0)  dias_fim'
+' FROM FERIAS as FE  WHERE '
+'(fe.COD = ''' + ttrab + ''') AND '
+' ( ((substring(dbo.dtos(GOZO_INI), 1, 6) >= ''' + formatDateTime('yyyymm',
    tproxima) + ''')  AND '
+' (substring(dbo.dtos(GOZO_INI), 1, 6) <=  '''
+   formatDateTime('yyyymm', ultimodiames(tfim)) + ''')) '
+ ' OR '
+ ' ((substring(dbo.dtos(GOZO_FIM), 1, 6) >= ''' + formatDateTime('yyyymm',
    tproxima) + ''')  AND '
+ ' (substring(dbo.dtos(GOZO_FIM), 1, 6) <= '''
+   formatDateTime('yyyymm', ultimodiames(tfim)) + ''')) '
+ ' ) ) foo ) fer ON (((YEAR(GOZO_FIM) = YEAR(sal.DATA)) and  (MONTH(GOZO_FIM) = MONTH(sal.DATA)))'
 + ' OR ((YEAR(GOZO_INI) = YEAR(sal.DATA)) and  (MONTH(GOZO_INI) = MONTH(sal.DATA))))'
  +' ORDER BY DATA ';

  adocltfolha := DevolveQuery(str, dircampotrabalho, '', adocltfolha);

  // while (ultimodiames(tproxima) <= tfim) do
  while (tproxima <= tfim) do
  begin
    numerodias := -1;
    decodedate(tproxima, ano, mes, dia);
    if mes = 2 then
      MeioMes := 14
    else
      MeioMes := 15;

    with adocltfolha do
    begin
      while (not eof) and (not FieldbyName('DATA').isnull) do
      begin
        if (formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime) <>
          formatDateTime('yyyymm', tproxima)) then
        begin
          next;
          continue;
        end;
        diasferias := 0;
        if (not FieldbyName('dias_ferias').isnull) then
          diasferias := FieldbyName('dias_ferias').asFloat;
        if (not FieldbyName('tdias').isnull) then
          numerodias := FieldbyName('tdias').asFloat
        else
          numerodias := 0;
        numerodias := numerodias + diasferias;
        break;
      end;
    end;
    if numerodias > (MeioMes - 1) then
      inc(nper, 1)
    else if numerodias = -1 then
      inc(nper, 1); // não existe folha
    {else
    begin
      // VERIFICA SE O TRABALHADOR  NÃO ESTÁ NA FOLHA PORQUE ESTÁ EM GOZO DE FERIAS
      dmadofinan.AtualQuery('FERIAS');
      dmadofinan.qrFerias.Filter := '(COD = ''' + ttrab + ''') AND ' +
        ' (GOZO_INI >= #' + formatDateTime('dd/mm/yyyy',
        PrimeiroDiaMes(tproxima)) + '#) ' + ' AND (GOZO_INI <= #' +
        formatDateTime('dd/mm/yyyy', ultimodiames(tproxima)) + '#) ';
      dmadofinan.qrFerias.Filtered := true;

      with dmadofinan.qrFerias do
      begin
        while not(eof = true) do
        begin
          tinicioAno := FieldbyName('GOZO_INI').AsDateTime;
          while (tinicioAno <= ultimodiames(tproxima)) and
            (tinicioAno <= FieldbyName('GOZO_FIM').AsDateTime) do
          begin
            tinicioAno := tinicioAno + 1;
            numerodias := numerodias + 1;
          end;
          break;
        end;
        dmadofinan.qrFerias.Filtered := false;
      end;
      if (numerodias = 0) then
      begin

        decodedate(tproxima, ano, mes, dia);
        DEC(mes, 1);
        if mes < 1 then
        begin
          mes := 12;
          DEC(ano, 1);
        end;
        tmesanterior := EncodeDate(ano, mes, 1);
        dmadofinan.qrFerias.Filter := '(COD = ''' + ttrab + ''') AND ' +
          ' (GOZO_INI >= #' + formatDateTime('dd/mm/yyyy',
          PrimeiroDiaMes(tmesanterior)) + '#) ' + ' AND (GOZO_INI <= #' +
          formatDateTime('dd/mm/yyyy', ultimodiames(tmesanterior)) + '#) ';
        dmadofinan.qrFerias.Filtered := true;

        with dmadofinan.qrFerias do
        begin
          while not(eof = true) do
          begin
            tinicioAno := FieldbyName('GOZO_INI').AsDateTime;
            while (tinicioAno <= ultimodiames(tmesanterior)) and
              (tinicioAno <= FieldbyName('GOZO_FIM').AsDateTime) do
            begin
              tinicioAno := tinicioAno + 1;
            end;
            while (tinicioAno <= ultimodiames(tproxima)) and
              (tinicioAno <= FieldbyName('GOZO_FIM').AsDateTime) do
            begin
              tinicioAno := tinicioAno + 1;
              numerodias := numerodias + 1;
            end;
            break;
          end;
          dmadofinan.qrFerias.Filtered := false;
        end;
      end;

      if numerodias > (MeioMes - 1) then
        inc(nper, 1)
    end;
    }
    decodedate(tproxima, ano, mes, dia);
    inc(mes, 1);
    if mes > 12 then
    begin
      mes := 1;
      inc(ano, 1);
    end;
    tproxima := EncodeDate(ano, mes, 01);
  end;

  result := nper;
  adocltfolha.Destroy;
  // adoFerias.Destroy;
end;





function TAtualizaFolha_Cliente.NPeridoDecimoAviso(tinicio, tfim: TDateTime;
  ttrab: string): integer;
var
  nper: integer;
  ano, mes, dia, ano2, mes2, dia2: word;
  numerodias: double;
  tinicioAno, tproxima, tmesanterior: TDateTime;
  MeioMes: integer;
  str: string;
begin
  result := 0;
  if ttrab = '' then
    exit;

  nper := 0;

  decodedate(tfim, ano, mes, dia);

  tinicioAno := EncodeDate(ano, 01, 01);
  // Determinação do inicio do perído aquisitivo

  if tinicio > tinicioAno then
  begin
    decodedate(tinicio, ano, mes, dia);
    decodedate(ultimodiames(tinicio), ano2, mes, dia2);

    if ((dia2 - dia) + 1) < 15 then
    begin
      if mes > 11 then
      begin
        mes := 1;
        inc(ano, 1);
      end
      else
        inc(mes, 1);
      tproxima := EncodeDate(ano, mes, 01);
    end
    else
      tproxima := tinicio;
  end
  else
    tproxima := tinicioAno;

  // Determinação do fIM do perído aquisitivo (QUE PODERÁ ser a data da demissão)
  decodedate(tfim, ano, mes, dia);

  if mes = 2 then
    MeioMes := 14
  else
    MeioMes := 15;

  if dia < MeioMes then
  begin
    DEC(mes, 1);
    if mes < 1 then
    begin
      mes := 12;
      DEC(ano, 1);
    end;
    tfim := ultimodiames(EncodeDate(ano, mes, 01));
  end;

  while (ultimodiames(tproxima) < tfim) do
  begin

    decodedate(tproxima, ano, mes, dia);
    if mes = 2 then
      MeioMes := 14
    else
      MeioMes := 15;

    inc(nper, 1);

    inc(mes, 1);
    if mes > 12 then
    begin
      mes := 1;
      inc(ano, 1);
    end;
    tproxima := EncodeDate(ano, mes, 01);
  end;
  // ULTIMO MES
  if (tproxima < tfim) then
  begin
    inc(nper, 1)
  end;

  result := nper;
end;

function TAtualizaFolha_Cliente.Pesquise_IRDep(tcod: string;
  tdata: TDateTime): integer;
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

  adoIrDepend := TAdoDataSet.create(self);
  str := 'SELECT * FROM IRDEPEND WHERE CODCAD = ''' + tcod + ''' ';
  adoIrDepend := DevolveQuery(str, dircampotrabalho, '', adoIrDepend);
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
      ndep := FieldbyName('NDEPEND').asInteger;
      next;
    end;

    if dataano <> 0 then
      result := ndep;

  end;
  adoIrDepend.Destroy;
end;

function TAtualizaFolha_Cliente.Pesquise_Dep(tcod: string;
  tdata: TDateTime): integer;
var
  ano, mes, dia, anoH, mesH, DiaH: word;
  limitedata: TDate;
  adocltfilhos: TAdoDataSet;
  str: string;

begin
  result := 0;
  decodedate(tdata, anoH, mesH, DiaH);

  adocltfilhos := TAdoDataSet.create(self);


  try
   limitedata := EncodeDate(anoH - 14, mesH, DiaH);
  except
   if (mesH = 2) then
     limitedata := EncodeDate(anoH - 14, mesH, DiaH-1)
   else
     limitedata := EncodeDate(anoH - 14, mesH, DiaH);
  end;

  str := 'SELECT * FROM CLTFILHO WHERE (CODCAD = ''' + tcod + ''')' +
    '  AND  SUBS(DTOS(NASC),1,6) >=''' + formatDateTime('yyyymm',
    limitedata) + '''';
  adocltfilhos := DevolveQuery(str, dircampotrabalho, '', adocltfilhos);

  result := adocltfilhos.RecordCount;
  {
    with adocltfilhos do
    begin
    if active = false then active := true;
    First;
    while not eof and (FieldbyName('CODCAD').asString = tcod) do
    begin
    if ((FieldbyNAme('DATA_CAD').isNull) or (FieldbyNAme('DATA_CAD').asDAteTime < tdata)) and
    (not FieldbyNAme('NASC').isNull) then
    begin
    DecodeDate(FieldbyNAme('NASC').asDateTime,ano,mes,dia);
    ano := ano + 14;
    if (ano > anoH) then
    INC(result,1)
    else
    if (ano = anoH) then
    begin
    if ( trunc(tdata) <= trunc(strtoDate('31/01/2002'))) and (mes > mesH) then
    INC(result,1)
    else
    if (trunc(tdata) > Trunc(strtoDate('31/01/2002'))) and (mes >= mesH) then
    INC(result,1);
    end;

    end;
    next;
    end;

    end;
  }
end;

function TAtualizaFolha_Cliente.ValoresFerias(ttrab: string; fim: TDateTime)
  : TObjFerias;
var
  adoFerias: TAdoDataSet;
  str: string;
begin
  result.Ferias := false;
  result.Salcontrib := 0;
  result.INSS := 0;
  str := 'SELECT * FROM FERIAS WHERE COD = ''' + ttrab + ''' AND ' +
    '(month(GOZO_INI) = ' + formatDateTime('mm', fim) + ') AND ' +
    '(year(GOZO_INI) = ' + formatDateTime('yyyy', fim) + ') ';
  adoFerias := DevolveQuery(str, dircampotrabalho, '', adoFerias);
  with adoFerias do
  begin
    if not Active then
      Active := true;
    First;
    if not eof then
    begin
      result.Ferias := true;
      result.Salcontrib := FieldbyName('VLR').asFloat +
        FieldbyName('TERCVLR').asFloat;
      result.INSS := FieldbyName('INSS').asFloat;
      result.SALFAM := FieldbyName('SALFAM').asFloat;
    end;
    // active := false;
  end;
end;

function TAtualizaFolha_Cliente.Valor_FGts(salario: double;
  tdata: TDateTime): double;
begin
  result := FGTS;
  if result <> 0 then
    result := ptTruncRound(((result / 100) * salario), 2);

end;

function TAtualizaFolha_Cliente.Em_Ferias(tcod: string;
  tdata: TDateTime): boolean;
var
  adoFerias: TAdoDataSet;
  str: string;
begin
  result := false;
  adoFerias := TAdoDataSet.create(self);
  str := 'SELECT * FROM FERIAS WHERE COD = ''' + tcod + ''' AND ' +
    '(month(GOZO_INI) = ' + formatDateTime('mm', tdata) + ') AND ' +
    '(year(GOZO_INI) = ' + formatDateTime('yyyy', tdata) + ') ';
  adoFerias := DevolveQuery(str, dircampotrabalho, '', adoFerias);
  with adoFerias do
  begin
    if Active = false then
      Active := true;
    if not eof then
      result := true;
  end;
end;


// Calc_inss (funcoes)

{ function TAtualizaFolha_Cliente.CalcSalbase(tcod: string; tsalbase: double;
  tadmi, tdata: TDateTime): double;
  begin
  result := tsalbase;
  adoCLTREAJ.Filter := 'TRAB = ''' + tcod + '''';
  adoCLTREAJ.Filtered := true;
  with adoCLTREAJ do
  begin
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
  adoCLTREAJ.Filtered := false;
  result := ptRound(result * SalMin, 2);
  end;
}

function TAtualizaFolha_Cliente.CalcSalbase(tcod: string; tsalbase: double;
  tadmi, tdata: TDateTime): double;
var
  tperc_confianca, tperc_reaj: double;
  salmin_calc: double;
  residuo: double;

begin
  result := tsalbase;
  tperc_confianca := 0;
  salmin_calc := 0;
  residuo := 0;

  adoCLTREAJ.Filter := 'TRAB = ''' + tcod + '''';
  adoCLTREAJ.Filtered := true;
  with adoCLTREAJ do
  begin
    while (not eof) do
    begin
      if (FieldbyName('DATA').AsDateTime <= tdata) then
      begin
        tperc_confianca := adoCLTREAJ.FieldbyName('PERCCONF').asFloat;
        if tperc_confianca < 0 then
          tperc_confianca := tperc_confianca * -1;

        tperc_reaj := adoCLTREAJ.FieldbyName('REAJ_CALC').asFloat;
        tperc_reaj := tperc_reaj + tperc_confianca;
        result := ptRound(result * (1 + (tperc_reaj / 100)), 4);

        // result := ptRound
        // (result * (1 + (FieldbyName('REAJ_CALC').asFloat / 100)), 4);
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

      end;
      next;
    end;
  end;
  adoCLTREAJ.Filtered := false;
  if (salmin_calc <> 0) then
    result := ptRound(result * salmin_calc, 2)
  else
    result := ptRound(result * SalMin, 2);

  result := result + residuo;

end;

function TAtualizaFolha_Cliente.PercConfSalbase(tcod: string; tsalbase: double;
  tadmi, tdata: TDateTime): double;
begin
  result := 0;
  adoCLTREAJ.Filter := '(TRAB = ''' + tcod + ''') and (PERCCONF <> 0)';
  adoCLTREAJ.Filtered := true;
  with adoCLTREAJ do
  begin
    while (not eof) do
    begin
      if (FieldbyName('DATA').AsDateTime <= tdata) then
      begin

        result := result + FieldbyName('PERCCONF').asFloat;

      end;
      next;
    end;
  end;
  adoCLTREAJ.Filtered := false;

end;

function TAtualizaFolha_Cliente.ReCalcSalbaseGrave(tcod: string;
  tsalbase: double; tadmi, tdata: TDateTime): double;
var
  salariomin: double;
begin
  result := tsalbase;
  adoCLTREAJ.Filter := 'TRAB = ''' + tcod + '''';
  adoCLTREAJ.Filtered := true;
  with adoCLTREAJ do
  begin
    while (not eof) do
    begin
      // if (FieldbyName('REAJ').asFloat <> 0) then
      // begin
      if (FieldbyName('DATA').AsDateTime <= tdata) then
      begin
        result := ptRound
          (result * (1 + (FieldbyName('REAJ').asFloat / 100)), 4);

        if formatDateTime('yyyy', FieldbyName('DATA').AsDateTime) >= '1994' then
        begin
          salariomin := Valor_SalMin(FieldbyName('DATA').AsDateTime);
          if (salariomin <> 0) then
          begin
            edit;
            FieldbyName('VLRSALMIN').asFloat := salariomin;
            FieldbyName('VLRSALBASE').asFloat :=
              ptRound(result * salariomin, 2);
            GraveRegistro(adoCLTREAJ, dmadofinan.PATH_TRABALHO, 'CLTREAJ');
            Post;
          end;
        end;
      end;
      // end;
      next;
    end;
  end;
  adoCLTREAJ.Filtered := false;
  result := ptRound(result * SalMin, 2);
end;

function TAtualizaFolha_Cliente.CalcSalMedio(tcod: string;
  tinicio, tfim: TDateTime; tsalmin: double): double;

var
  nperiodo: double;
  ano, mes, dia: word;
  ano2, mes2, dia2: word;
  primeira, ultima: TDateTime;
  tot_hxn, tot_hxa, tot_hxs, tot_gratif, tot_fen, tot_hxa_n, Dias: double;
  str: string;
  adocltfolha: TAdoDataSet;
  DiaCodigo: TDiaCodigo;
  diasgozo, diasperiodo: double;
  me_diasmensal: double;
  dia_real, extraN, ndiasnomes, nmeses: double;
begin
  result := 0;

  str := 'SELECT   CLTFOLHA.trab,CLTFOLHA.DATA,SUM(CLTFOLHA.salario) AS salario, SUM(CLTFOLHA.gratif) AS gratif, '
    + '  SUM(CLTFOLHA.vlr_hxa) AS vlr_hxa, SUM(CLTFOLHA.hx) AS hx, SUM(CLTFOLHA.vlr_hxn) '
    + ' AS vlr_hxn, SUM(CLTFOLHA.hxa) AS hxa, SUM(CLTFOLHA.hxn) AS hxn, SUM(CLTFOLHA.hxs) AS hxs, SUM(CLTFOLHA.vlr_hxs) AS vlr_hxs '
    + ' FROM  NOVACLTFOLHA  CLTFOLHA ' + ' WHERE        (CLTFOLHA.trab = ''' + tcod
    + ''') AND ' + ' (substr(dtos(CLTFOLHA.data), 1, 6) >= ''' +
    formatDateTime('yyyymm', tinicio) + ''') ' +
    ' AND (substr(dtos(CLTFOLHA.data), 1, 6) <= ''' + formatDateTime('yyyymm',
    tfim) + ''') ' + ' GROUP BY TRAB,DATA ' + ' ORDER BY DATA ';

  adocltfolha := TAdoDataSet.create(self);
  adocltfolha := DevolveQuery(str, dircampotrabalho, '', adocltfolha);
  with adocltfolha do
  begin

    tot_hxn := 0; // diarias horas extra
    tot_hxa := 0;
    tot_hxs := 0;
    tot_fen := 0; // total domingos e feriados noturnos
    tot_hxa_n := 0; // total horasextre noturno
    tot_gratif := 0;
    primeira := 0;

    while (not eof) do
    begin
      if primeira = 0 then
        primeira := FieldbyName('DATA').AsDateTime;
      Dias := Dias + FieldbyName('HX').asFloat;
      tot_hxs := tot_hxs + FieldbyName('HXS').asFloat;
      tot_hxn := tot_hxn + FieldbyName('VLR_HXN').asFloat;
      tot_hxa := tot_hxa + FieldbyName('HXA').asFloat;
      tot_gratif := tot_gratif + FieldbyName('GRATIF').asFloat;
      ultima := FieldbyName('DATA').AsDateTime;
      next;
    end;
    if (tot_hxn > 0) then
    begin
      DiaCodigo := Calcule_HorasNoturna(tinicio, tfim, tcod);
      tot_hxn := DiaCodigo.DiariasN;
      tot_fen := DiaCodigo.Horas_FEN;
      tot_hxs := DiaCodigo.Horas_FE - DiaCodigo.Horas_FEN;
      tot_hxa := DiaCodigo.Horas_Extra - DiaCodigo.Horas_ExtraN;
      tot_hxa_n := DiaCodigo.Horas_ExtraN;
      // parei

    end;

    decodedate(PrimeiroDiaMes(tinicio), ano, mes, dia);
    decodedate(ultimodiames(tfim), ano2, mes2, dia2);
    nperiodo := (ano2 - ano) * 12;
    nperiodo := nperiodo + ((mes2 - mes) + 1);

    diasgozo := 0;
    // diasgozo := Calcule_NDiasGozodeFeriasnoPeriodo(tinicio, tfim, tcod);
    diasperiodo := (DaysBetween(ultimodiames(tfim),
      PrimeiroDiaMes(tinicio)) + 1);

    // me_diasmensal := (diasperiodo / nperiodo);

    me_diasmensal := 365 / 12;

    // if True then


    // nperiodo := (diasperiodo - diasgozo) / me_diasmensal;

    if tot_hxs <> 0 then // domingo
      tot_hxs := Domingo_HExtra(tot_hxs, tsalmin);
    if tot_hxa <> 0 then
      tot_hxa := Normal_HExtra(tot_hxa, tsalmin);
    if tot_fen <> 0 then // domingo
      tot_fen := Domingo_HExtra(tot_fen, tsalmin);
    if tot_hxa_n <> 0 then
      tot_hxa_n := Normal_HExtra(tot_hxa_n, tsalmin);

    if (tot_hxn <> 0) or (tot_hxa_n <> 0) or (tot_fen <> 0) then
    begin
      // ndiasnomes := (DaysBetween(tfim, tinicio) + 1) / nperiodo;
      // dia_real := ptRound(tsalmin / ndiasnomes, 4);
      if (tot_hxn <> 0) then
      begin
        dia_real := ptRound(tsalmin / me_diasmensal, 4);
        tot_hxn := ptRound(((tot_hxn / 8) * dia_real), 2);
      end;

      tot_hxn := ((tot_hxn + tot_fen + tot_hxa_n) * 0.25) + tot_fen + tot_hxa_n;
    end;
    result := (tot_hxs + tot_hxn + tot_hxa + tot_gratif);
    if result = 0 then
      exit;
    if nperiodo > 0 then
      result := (result / nperiodo);
  end;
end;

function TAtualizaFolha_Cliente.Domingo_HExtra(thoras, tsal: double): double;
begin
  if thoras = 0 then
    result := 0
  else
  begin
    // if (self.inicio < strtodate('01/01/2012')) then
    // result := ptRound((thoras * (tsal/240)),2)
    // else
    result := ptRound((thoras * ((tsal / DivisorHE(self.fim)) * 2.0)), 2);
  end;
end;

function TAtualizaFolha_Cliente.Normal_HExtra(thoras, tsal: double): double;
begin
  if thoras = 0 then
    result := 0
  else
    result := ptRound((thoras * ((tsal / DivisorHE(self.fim)) * 1.5)), 2);
end;

function TAtualizaFolha_Cliente.Noturno_HExtra(thoras, tsal: double): double;
begin
  if thoras = 0 then
    result := 0
  else
    result := ptRound((thoras * ((tsal / DivisorHE(self.fim)) * 2.25)), 2);
end;

function TAtualizaFolha_Cliente.Calcule_HorasNoturna(tinicio, tfim: TDateTime;
  tcod: string): TDiaCodigo;
var
  ocltponto: TAdoDataSet;
  str: string;
  dataponto, fim_ponto: TDateTime;
  j, i, DiaInicial, ilistponto: integer;
  oListPonto: TList;
  oponto: TObjPonto;
  campo: string;
  ind_tab: integer;
  oCodigo: TCLTCodigo;
  desconta_remun: boolean;
  DiaCodigo: TDiaCodigo;

  vet_Sabado: TStringList;
begin

  DiaCodigo := TDiaCodigo.create;
  with DiaCodigo do
  begin
    SetLength(VetCod, 1);
    VetCod[0] := '  ';
    Diarias := 0;
    Horas_Extra := 0;
    Diarias_ADC := 0;
    GRATIF_ADC := 0;
    Horas_ExtraN := 0;
    Horas_FEN := 0;
  end;
  result := DiaCodigo;
  ocltponto := TAdoDataSet.create(self);
  oListPonto := Peg_Ponto_LongoPeriodo(tinicio, tfim);
  if oListPonto.Count = 0 then
    exit;

  str := 'SELECT * FROM CLTPONTO WHERE  (TIPOMOV = ''D'') AND ' + ' (TRAB = '''
    + tcod + ''') AND ' + ' (DATA >= CTOD(''' + formatDateTime('mm/dd/yyyy',
    TObjPonto(oListPonto[0]).semana) + ''')) AND ' + ' (DATA <= CTOD(''' +
    formatDateTime('mm/dd/yyyy', TObjPonto(oListPonto[oListPonto.Count - 1])
    .semana) + ''')) ' + ' ORDER BY DATA';
  ocltponto := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', ocltponto);

  // adocltponto.Filter := 'TRAB = '''  +tcod + '''';
  // adocltponto.Filtered := true;
  ilistponto := 0;
  vet_Sabado := TStringList.create;
  for i := 1 to 4 do
    vet_Sabado.add(' ' + inttostr(i));
  for i := 1 to 9 do
    vet_Sabado.add('.' + inttostr(i));

  with ocltponto do
    while not eof do
    begin
      dataponto := 0;
      for i := ilistponto to oListPonto.Count - 1 do
      begin
        if (TObjPonto(oListPonto[i]).semana = FieldbyName('DATA').AsDateTime)
        then
        begin
          ilistponto := i;
          dataponto := FieldbyName('DATA').AsDateTime;
          break;
        end;
      end;
      if dataponto = 0 then
      begin
        next;
        continue;
      end;
      oponto := TObjPonto(oListPonto[ilistponto]);
      while not eof and (dataponto = FieldbyName('DATA').AsDateTime) do
      begin
        for j := oponto.DiaInicial to oponto.DiaFinal do
        begin
          campo := 'DIA' + trim(inttostr(j));
          if trim(FieldbyName(campo).asString) = '' then
            continue;
          ind_tab := TABCODIGo.IndexOf(FieldbyName(campo).asString);
          if ind_tab = -1 then
          begin
            ShowMessage('Tabela de Codigo Incoerente :' + FieldbyName(campo)
              .asString);
            continue;
          end;
          oCodigo := TCLTCodigo(TABCODIGo.Objects[ind_tab]);

          if oCodigo.INDCod = 'FI' then
          begin
            // oTrab.Vet7.FI := oTrab.Vet7.FI + 1;
            desconta_remun := true;

          end;
          if trim(oCodigo.INDCod) = 'A' then
          begin

            // oTrab.Vet7.Doenca := oTrab.Vet7.Doenca + 1;

          end;
          if oCodigo.INDCod = 'FE' then
          begin
            // oTrab.Vet7.FE := oTrab.Vet7.FE + 1;
            if (oponto.temDomingo) and (j = oponto.IndDomingo) then
              desconta_remun := true;

          end;

          // horario normal

          if oCodigo.Diarias > 0 then
          begin

            if (fim < strtodate('01/01/2012')) then
            begin

              if (oponto.IndDomingo = j) and (oCodigo.Horas_Efetivas > 0) then
              begin
                // CodGLeba.HorasFe := CodGLeba.HorasFe + oCodigo.Diarias;
                DiaCodigo.Horas_Extra := DiaCodigo.Horas_Extra +
                  oCodigo.Diarias;
                if (FieldbyName('NOTURNO').asString = 'X') then
                begin
                  // CodGLeba.HorasFeN := CodGLeba.HorasFeN + oCodigo.Diarias;
                  DiaCodigo.Horas_ExtraN := DiaCodigo.Horas_ExtraN +
                    oCodigo.Diarias;
                end;
              end
              else // caso de sabado
                if ((oponto.IndDomingo - 1) = j) and
                  (vet_Sabado.IndexOf(oCodigo.INDCod) <> -1) then
                begin
                  // CodGLeba.Diarias := CodGLeba.Diarias + ( oCodigo.Diarias * 2);
                  DiaCodigo.Diarias := DiaCodigo.Diarias +
                    (oCodigo.Diarias * 2);
                  if (FieldbyName('NOTURNO').asString = 'X') then
                  begin
                    // CodGLeba.DiariasN := CodGLeba.DiariasN + ( oCodigo.Diarias * 2);
                    DiaCodigo.DiariasN := DiaCodigo.DiariasN +
                      (oCodigo.Diarias * 2);

                  end;
                end
                else
                begin
                  // CodGLeba.Diarias := CodGLeba.Diarias + oCodigo.Diarias;
                  DiaCodigo.Diarias := DiaCodigo.Diarias + oCodigo.Diarias;
                  if (FieldbyName('NOTURNO').asString = 'X') then
                  begin
                    // CodGLeba.DiariasN := CodGLeba.DiariasN + oCodigo.Diarias;
                    DiaCodigo.DiariasN := DiaCodigo.DiariasN + oCodigo.Diarias;
                  end;
                end;
            end
            else
            begin

              if ((oponto.IndDomingo - 1) = j) and
                (vet_Sabado.IndexOf(oCodigo.INDCod) <> -1) and
                (not SegundoDSRAtivo(dataponto + (j - 1))) then // EC 141/2026
              begin
                DiaCodigo.Diarias := DiaCodigo.Diarias + (oCodigo.Diarias * 2);
                if (FieldbyName('NOTURNO').asString = 'X') then
                begin
                  DiaCodigo.DiariasN := DiaCodigo.DiariasN +
                    (oCodigo.Diarias * 2);

                end;
              end
              else
              begin
                // CodGLeba.Diarias := CodGLeba.Diarias + oCodigo.Diarias;
                DiaCodigo.Diarias := DiaCodigo.Diarias + oCodigo.Diarias;
                if (FieldbyName('NOTURNO').asString = 'X') then
                begin
                  // CodGLeba.DiariasN := CodGLeba.DiariasN + oCodigo.Diarias;
                  DiaCodigo.DiariasN := DiaCodigo.DiariasN + oCodigo.Diarias;
                end;
              end;
            end;
          end;
          if oCodigo.HorasFe > 0 then
          begin
            // CodGLeba.HorasFe := CodGLeba.HorasFe + oCodigo.HorasFe;
            DiaCodigo.Horas_FE := DiaCodigo.Horas_FE + oCodigo.HorasFe;
            if (trim(FieldbyName('NOTURNO').asString) = 'X') then
            begin
              // CodGLeba.HorasFeN := CodGLeba.HorasFeN + oCodigo.HorasFe;
              DiaCodigo.Horas_FEN := DiaCodigo.Horas_FEN + oCodigo.HorasFe;

            end;
          end;
          if oCodigo.Horas50 > 0 then
          begin
            DiaCodigo.Horas_Extra := DiaCodigo.Horas_Extra + oCodigo.Horas50;
            if (trim(FieldbyName('NOTURNO').asString) = 'X') then
            begin
              DiaCodigo.Horas_ExtraN := DiaCodigo.Horas_ExtraN +
                oCodigo.Horas50;
            end;
          end;

          { if oCodigo.Horas50 > 0 then
            begin
            CodGLeba.Horas50 := CodGLeba.Horas50 + oCodigo.Horas50;
            if (trim(FieldbyName('NOTURNO').AsString) = 'X') then
            begin
            CodGLeba.Horas50N := CodGLeba.Horas50N + oCodigo.Horas50;
            end;
            end;
            if (fim < strtodate('01/01/2012')) then
            begin

            if oCodigo.Horas100 > 0 then
            begin
            CodGLeba.Horas100 := CodGLeba.Horas100 + oCodigo.Horas100;

            //DiaCodigo.Horas_extra := DiaCodigo.Horas_Extra + oCodigo.Horas100;
            end;
            end; }
          // HORAS EFETIVAMENTE TRABALHADAS

          { if oCodigo.Horas_Efetivas > 0 then
            begin
            if ((oPonto.IndDomingo -1 ) = j) and (trim(ocodigo.indcod) = 'X') then
            begin
            // CodGLeba.Horas_Efetivas := CodGLeba.Horas_Efetivas + (oCodigo.Horas_Efetivas/2);
            if (indgratif > -1) then
            begin
            // CodGLeba.Diarias_ADC := CodGLeba.Diarias_ADC   + ( (oCodigo.Horas_Efetivas/2) * (ogratifica.perc_diaria/100));
            DiaCodigo.Diarias_ADC := DiaCodigo.Diarias_ADC + ( (oCodigo.Horas_Efetivas/2) *  (ogratifica.perc_diaria/100));
            end;
            end
            else
            begin
            if (indgratif > -1) then
            begin
            //CodGLeba.Diarias_ADC := CodGLeba.Diarias_ADC   + ( oCodigo.Horas_Efetivas * (ogratifica.perc_diaria/100));
            DiaCodigo.Diarias_ADC := DiaCodigo.Diarias_ADC + ( oCodigo.Horas_Efetivas *  (ogratifica.perc_diaria/100));
            end;
            // CodGLeba.Horas_Efetivas := CodGLeba.Horas_Efetivas + oCodigo.Horas_Efetivas;
            end;
            end;
          }
          // gratificação por lançamento simples  (quantidade informada x preço)
          // ovet3.Dados[j-1] := DiaCodigo;
        end;

        // oGleba.Semana[i] := CodGleba;
        // oTRab.Vet2.Objects[ind_Gleba] := TObjGleba(oGleba);
        next;
      end;
    end;

  result := DiaCodigo;
  // adocltponto.Filtered := false;
  // ocltponto.Next;
  ocltponto.Destroy;
end;
// ocltponto.Destroy;

function TAtualizaFolha_Cliente.TaxaInss(tdata: TDateTime;
  tvalor: double): double;
var
  tdataatual: TDateTime;
  tactive: boolean;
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
  decodedate(admi, aa, mm, dd);

  decodedate(opcao, aa1, mm1, dd1);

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

function TAtualizaFolha_Cliente.Valor_DeduzIR(tdata: TDateTime): double;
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

function TAtualizaFolha_Cliente.PesqDeduzIR(tcod: string;
  tdata: TDateTime): double;
begin
  //
  result := Pesquise_IRDep(tcod, tdata);
  if result <> 0 then
    result := ptRound(result * Valor_DeduzIR(tdata), 2);

end;

// modificado em 2023 (ajuste de LULA)
function TAtualizaFolha_Cliente.CalcIRF(tcod: string; tdata: TDateTime;
  tvalor, tinss: double): double;

var
  // tdataatual : TDateTime;
  pesquise_depend: boolean;
  irded: double;
  ajusteLula : double;
  reducao:double;
  salarioOriginal:double;
begin
  result := 0;
  ajusteLula := 528.00;
  salarioOriginal := tvalor;
  tvalor := tvalor;

  pesquise_depend := false;
  irded := 0;
  if not pesquise_depend then
  begin
    irded := PesqDeduzIR(tcod, tdata);
   //
    pesquise_depend := true;
  end;
    if (formatDateTime('yyyymm', tdata) >= '200305') then
    begin
        if ((irded + tinss) > ajusteLula) then
        begin
           tvalor := tvalor - (tinss+ irded);
        end
        else
        begin
          tvalor := tvalor - ajusteLula;
        end;
    end
    else
    begin
       tvalor := tvalor - (tinss+ irded);
    end;


  with adoTabIR do
  begin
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
        if (formatDateTime('yyyymm', tdata) >= '202601') then
        begin
           reducao := 0.0;
           if (salarioOriginal <= 5000.00) then
           begin
               result := 0.0;
           end
           else
           if (salarioOriginal > 5000.00) and (salarioOriginal <= 7350.00) then
           begin
               reducao := (978.62 - (salarioOriginal * 0.133145) );
               result := result - reducao;
               if (result < 0) then result := 0;

           end;

        end;

      end;
    end;
  end;
end;

{
 anterior
function TAtualizaFolha_Cliente.CalcIRF(tcod: string; tdata: TDateTime;
  tvalor, tinss: double): double;

var
  // tdataatual : TDateTime;
  pesquise_depend: boolean;
  irded: double;
begin
  result := 0;
  tvalor := tvalor - tinss;
  pesquise_depend := false;
  irded := 0;
  with adoTabIR do
  begin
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
 }


function TAtualizaFolha_Cliente.Calcule_NPeriodosDecimo(tinicio,
  tfim: TDateTime; tcod: string): TAdoDataSet;
  function DevolveFaltas(tponto: string): integer;
  var
    i: integer;
    cont: integer;
  begin
    result := 0;
    tponto := trim(tponto);
    cont := Length(tponto);
    i := 1;
    while i < cont do
    begin
      if (copy(tponto, i, 2) = 'FI') or (copy(tponto, i, 2) = '  ') then
        inc(result);
      inc(i, 2);
    end;
  end;
  function DevolveFaltasINSS(tponto: string): integer;
  var
    i: integer;
    cont: integer;
  begin
    result := 0;
    tponto := trim(tponto);
    cont := Length(tponto);
    i := 1;
    while i < cont do
    begin
      if ((copy(tponto, i, 2) = 'AP') or (copy(tponto, i, 2) = 'AD') or
        (copy(tponto, i, 2) = 'AT') or (copy(tponto, i, 2) = 'AI')) then
        inc(result);
      inc(i, 2);
    end;
  end;

var
  // ocltponto: TAdoDataSet;
  str: string;
  dataponto, fim_ponto: TDateTime;
  j, i, DiaInicial, ilistponto: integer;
  oListPonto: TList;
  oponto: TObjPonto;
  campo: string;
  ind_tab: integer;
  oCodigo: TCLTCodigo;
  desconta_remun: boolean;
  adoPeriodo: TAdoDataSet;
  vet_Sabado: TStringList;
  tdata: TDateTime;
  aa, mm, dd: word;
  faltasper, num_faltas, num_faltas_inss: integer;
  tret: boolean;
  PeriodosAfastado: TAdoDataSet;
  inicio_afast, fim_afast: TDate;
begin

  // result := 0;

  adoPeriodo := TAdoDataSet.create(self);
  with adoPeriodo.FieldDefs.AddFieldDef do
  begin
    Name := 'Trab';
    DataType := ftString;
    Size := 4;
  end;

  with adoPeriodo.FieldDefs.AddFieldDef do
  begin
    Name := 'Inicio';
    DataType := ftDate;
  end;
  with adoPeriodo.FieldDefs.AddFieldDef do
  begin
    Name := 'Fim';
    DataType := ftDate;
  end;
  with adoPeriodo.FieldDefs.AddFieldDef do
  begin
    Name := 'DiasMes';
    DataType := ftBCD;
  end;
  with adoPeriodo.FieldDefs.AddFieldDef do
  begin
    Name := 'DiasFalta';
    DataType := ftBCD;
  end;
  with adoPeriodo.FieldDefs.AddFieldDef do
  begin
    Name := 'DiasINSS';
    DataType := ftBCD;
  end;

  with adoPeriodo.FieldDefs.AddFieldDef do
  begin
    Name := 'DiasTrab';
    DataType := ftBCD;
  end;
  with adoPeriodo.FieldDefs.AddFieldDef do
  begin
    Name := 'DescontaDecimo';
    DataType := ftBoolean;
  end;

  with adoPeriodo.FieldDefs.AddFieldDef do
  begin
    Name := 'DataAfastado';
    DataType := ftDate;
  end;
  with adoPeriodo.FieldDefs.AddFieldDef do
  begin
    Name := 'Dataretorno';
    DataType := ftDate;
  end;
  with adoPeriodo.FieldDefs.AddFieldDef do
  begin
    name := 'ENT_TPSEFIP';
    DataType := ftString;
    Size := 2;

  end;
  with adoPeriodo.FieldDefs.AddFieldDef do
  begin
    name := 'SAI_TPSEFIP';
    DataType := ftString;
    Size := 2;

  end;

  adoPeriodo.CreateDataSet;
  // if (tcod = '8850') then
  // result := 0;

  PeriodosAfastado := self.TabelaPeriodosAfastados(tinicio, tfim, tcod);

  tdata := tinicio;
  while tdata < tfim do
  begin
    adoPeriodo.Insert;
    adoPeriodo.FieldbyName('DiasFalta').asFloat := 0;
    adoPeriodo.FieldbyName('DescontaDecimo').AsBoolean := false;
    adoPeriodo.FieldbyName('DiasTrab').asFloat := 0;
    adoPeriodo.FieldbyName('TRAB').asString := tcod;
    adoPeriodo.FieldbyName('Inicio').AsDateTime := tdata;
    if (ultimodiames(tdata) > tfim) then
    begin
      adoPeriodo.FieldbyName('Fim').AsDateTime := tfim;
    end
    else
      adoPeriodo.FieldbyName('Fim').AsDateTime := ultimodiames(tdata);

    tdata := adoPeriodo.FieldbyName('Fim').AsDateTime + 1;

    adoPeriodo.FieldbyName('DiasMes').asFloat :=
      DaysBetween(adoPeriodo.FieldbyName('Inicio').AsDateTime,
      adoPeriodo.FieldbyName('Fim').AsDateTime) + 1;
    adoPeriodo.FieldbyName('DATAAfastado').AsDateTime := 0;
    adoPeriodo.FieldbyName('DATARetorno').AsDateTime := 0;
    adoPeriodo.Post;
  end;

  if (PeriodosAfastado <> nil) and (PeriodosAfastado.RecordCount > 0) then
  begin
    PeriodosAfastado.Sort := 'INICIO';
    PeriodosAfastado.First;
    while not PeriodosAfastado.eof do
    begin
      adoPeriodo.First;
      while not adoPeriodo.eof do
      begin
        if (((adoPeriodo.FieldbyName('INICIO').AsDateTime >=
          PeriodosAfastado.FieldbyName('INICIO').AsDateTime)
          // inicia afastam..
          and (adoPeriodo.FieldbyName('INICIO').AsDateTime <=
          PeriodosAfastado.FieldbyName('FIM').AsDateTime)) or

          ((adoPeriodo.FieldbyName('INICIO').AsDateTime >= // todo dentro
          PeriodosAfastado.FieldbyName('INICIO').AsDateTime) and
          (adoPeriodo.FieldbyName('FIM').AsDateTime <=
          PeriodosAfastado.FieldbyName('FIM').AsDateTime)) or

          ((adoPeriodo.FieldbyName('FIM').AsDateTime >=
          PeriodosAfastado.FieldbyName('INICIO').AsDateTime)
          // encerra afastam..
          and (adoPeriodo.FieldbyName('FIM').AsDateTime <=
          PeriodosAfastado.FieldbyName('FIM').AsDateTime))) then
        // está dentro do periodo.....
        begin
          adoPeriodo.edit;
          adoPeriodo.FieldbyName('DATARETORNO').AsDateTime :=
            PeriodosAfastado.FieldbyName('FIM').AsDateTime;
          adoPeriodo.FieldbyName('DATAAFASTADO').AsDateTime :=
            PeriodosAfastado.FieldbyName('INICIO').AsDateTime;
          adoPeriodo.FieldbyName('ENT_TPSEFIP').asString :=
            PeriodosAfastado.FieldbyName('ENT_TPSEFIP').asString;
          adoPeriodo.FieldbyName('SAI_TPSEFIP').asString :=
            PeriodosAfastado.FieldbyName('SAI_TPSEFIP').asString;

          fim_afast := adoPeriodo.FieldbyName('FIM').AsDateTime;
          inicio_afast := adoPeriodo.FieldbyName('INICIO').AsDateTime;

          if (adoPeriodo.FieldbyName('INICIO').AsDateTime <
            PeriodosAfastado.FieldbyName('INICIO').AsDateTime) then
            inicio_afast := PeriodosAfastado.FieldbyName('INICIO').AsDateTime;

          if (adoPeriodo.FieldbyName('FIM').AsDateTime >
            PeriodosAfastado.FieldbyName('FIM').AsDateTime) then
            fim_afast := PeriodosAfastado.FieldbyName('FIM').AsDateTime;
          adoPeriodo.FieldbyName('DIASINSS').asFloat :=
            adoPeriodo.FieldbyName('DIASINSS').asFloat + DaysBetween(fim_afast,
            inicio_afast) + 1;
          adoPeriodo.Post;
        end;
        adoPeriodo.next;
      end;
      PeriodosAfastado.next;

    end;

  end;
  adoPeriodo.First;

  while not adoPeriodo.eof do
  begin
    if (adoPeriodo.FieldbyName('DIASINSS').asFloat = adoPeriodo.FieldbyName
      ('DIASMES').asFloat) then
    begin
      adoPeriodo.next;
      continue;
    end;
    num_faltas := 0;
    i := dmadofinan.AtualizaQueries.IndexOf('NOVACLTFOLHA');
    if TAtualizaQueries(dmadofinan.AtualizaQueries.Objects[i]).atualizado = false
    then
      TAtualizaQueries(dmadofinan.AtualizaQueries.Objects[i]).atualize();
    with TAtualizaQueries(dmadofinan.AtualizaQueries.Objects[i]).adodataset do
    begin
      Filter := '(TRAB = ''' + tcod + ''')  AND ' + ' (DATA >= #' +
        formatDateTime('dd/mm/yyyy', adoPeriodo.FieldbyName('INICIO')
        .AsDateTime) + '#) AND ' + ' (DATA <= #' + formatDateTime('dd/mm/yyyy',
        adoPeriodo.FieldbyName('FIM').AsDateTime) + '#) ';
      Filtered := true;
      while not eof do
      begin
        tret := false;
        if formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)
          = formatDateTime('yyyymm', inicio) then
        begin
          decodedate(inicio, aa, mm, dd);
          faltasper := DevolveFaltas(copy(FieldbyName('PONTO').asString,
            (dd * 2) - 1));
          num_faltas := num_faltas + faltasper;

          tret := true;
        end;
        if formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)
          = formatDateTime('yyyymm', fim) then
        begin
          decodedate(inicio, aa, mm, dd);
          faltasper := DevolveFaltas(copy(FieldbyName('PONTO').asString, 1,
            (dd * 2)));
          num_faltas := num_faltas + faltasper;

          tret := true;
        end;
        if not tret then
        begin
          faltasper := DevolveFaltas(FieldbyName('PONTO').asString);
          num_faltas := num_faltas + faltasper;

        end;
        next;
      end;

      Filtered := false;
    end;
    adoPeriodo.edit;
    adoPeriodo.FieldbyName('DiasFalta').asFloat := num_faltas;
    adoPeriodo.Post;

    ilistponto := 0;

    adoPeriodo.next;
  end;
  result := adoPeriodo;
end;

// Pesquisa Tabela OBSSEFIP para determinar periodos de afatamento no inss
// de um trabalhador dentro de um intervalo ( data1 a data2)
function TAtualizaFolha_Cliente.TabelaPeriodosAfastados(tdata1,
  tdata2: TDateTime; tcod: string): TAdoDataSet;
var
  PeriodosAfastados: TAdoDataSet;
begin

  if (tcod <> '') then
  begin
    dmadofinan.AtualQuery('OBSSEFIP');
    dmadofinan.QrSEFIP.Filtered := false;
    dmadofinan.QrSEFIP.Filter := 'COD = ''' + tcod + '''';

    dmadofinan.QrSEFIP.Filtered := true;
  end;
  if dmadofinan.QrSEFIP.RecordCount = 0 then
  begin
    dmadofinan.QrSEFIP.Filtered := false;
    result := nil;
    exit;
  end;

  PeriodosAfastados := TAdoDataSet.create(nil);
  with PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    Name := 'INICIO';
    DataType := ftDate;
  end;
  with PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    Name := 'FIM';
    DataType := ftDate;
  end;

  With PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    name := 'COD';
    DataType := ftString;
    Size := 4;
  end;
  With PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    name := 'ENT_TPSEFIP';
    DataType := ftString;
    Size := 2;
  end;
  With PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    name := 'SAI_TPSEFIP';
    DataType := ftString;
    Size := 2;
  end;
  With PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    name := 'DIAS_ATESTADO';
    DataType := ftInteger;
  end;
  With PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    name := 'DIAS_AFASTADO';
    DataType := ftInteger;
  end;

  PeriodosAfastados.CreateDataSet;

  // Pressuponho que o adotabsefip está filtrado para este trabalhador e não está vazio
  // está ordenado por data decrescente(da mais recente à mais antiga)
  // por tipo ( primeiro entradas(E))

  while not dmadofinan.QrSEFIP.eof do
  begin
    if (dmadofinan.QrSEFIP.FieldbyName('TPSEFIP').asString = 'Q1') or
      (dmadofinan.QrSEFIP.FieldbyName('TPSEFIP').asString = 'Z1') then
    begin
      dmadofinan.QrSEFIP.next;
      continue;
    end;
    // só interessam os registros cuja datas indiquem uma situação de afastamento
    // ou retorno dentro do periodo
    // os afastamentos anteriores ao inicio do periodo devem constar da lista
    // se houver um retorno antes do periodo desejado, todos os eventos anteriores são
    // irrelevante para esta análise
    if (dmadofinan.QrSEFIP.FieldbyName('TIPO').asString = 'E') and
      (dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime < tdata1) then
      break;
    // inicia a inserção , necessáriamente deve ser uma saida (seja dentro do periodo ou não
    if (trim(dmadofinan.QrSEFIP.FieldbyName('TIPO').asString) = 'S') then
    begin
      PeriodosAfastados.Insert;
      PeriodosAfastados.FieldbyName('COD').asString :=
        dmadofinan.QrSEFIP.FieldbyName('COD').asString;
      PeriodosAfastados.FieldbyName('SAI_TPSEFIP').asString :=
        dmadofinan.QrSEFIP.FieldbyName('TPSEFIP').asString;
      PeriodosAfastados.FieldbyName('INICIO').AsDateTime :=
        dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').AsDateTime;

      PeriodosAfastados.FieldbyName('DIAS_ATESTADO').asInteger := 0;
      if (not dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').isnull) and
        (dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').AsDateTime >
        dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime) then
      begin
        PeriodosAfastados.FieldbyName('DIAS_ATESTADO').asInteger :=
          DaysBetween(dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').AsDateTime,
          dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime);

      end;
      PeriodosAfastados.Post;
      dmadofinan.QrSEFIP.next;

      continue;

    end;
    if trim(dmadofinan.QrSEFIP.FieldbyName('TIPO').asString) = 'E' then
    begin
      // if (PeriodosAfastados.RecordCount = 0) then
      // begin
      // ShowMessage
      // ('Erro Tabela Sefip Falta Saida Para esta Entrada Trab:' +
      // dmadofinan.QrSEFIP.FieldbyName('COD').asString);
      PeriodosAfastados.Insert;
      PeriodosAfastados.FieldbyName('COD').asString :=
        dmadofinan.QrSEFIP.FieldbyName('COD').asString;
      PeriodosAfastados.FieldbyName('FIM').AsDateTime :=
        dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime;
      PeriodosAfastados.FieldbyName('ENT_TPSEFIP').asString :=
        dmadofinan.QrSEFIP.FieldbyName('TPSEFIP').asString;

      PeriodosAfastados.Post;
      dmadofinan.QrSEFIP.next;
      if dmadofinan.QrSEFIP.eof then
      begin
        ShowMessage('Entrada sem Saida??? :' + PeriodosAfastados.FieldbyName
          ('COD').asString);
        continue;
      end;
      PeriodosAfastados.edit;
      // PeriodosAfastados.FieldbyName('COD').asString :=
      // dmadofinan.QrSEFIP.FieldbyName('COD').asString;
      PeriodosAfastados.FieldbyName('SAI_TPSEFIP').asString :=
        dmadofinan.QrSEFIP.FieldbyName('TPSEFIP').asString;
      PeriodosAfastados.FieldbyName('INICIO').AsDateTime :=
        dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').AsDateTime;

      PeriodosAfastados.FieldbyName('DIAS_ATESTADO').asInteger := 0;
      if (not dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').isnull) and
        (dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').AsDateTime >
        dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime) then
      begin
        PeriodosAfastados.FieldbyName('DIAS_ATESTADO').asInteger :=
          DaysBetween(dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').AsDateTime,
          dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime);

      end;

      PeriodosAfastados.Post;
    end;
    dmadofinan.QrSEFIP.next;
  end;
  dmadofinan.QrSEFIP.Filtered := false;
  if (PeriodosAfastados.RecordCount = 0) then
    exit;
  PeriodosAfastados.First;
  // ponha uma data absurdamente grande quando a data de volta não tiver sido determinadad
  with PeriodosAfastados do
  begin
    while not eof do
    begin
      if (FieldbyName('FIM').isnull) then
      begin
        edit;
        FieldbyName('FIM').AsDateTime := MaxDateTime; // tdataaquis + 1;
        Post;
      end;
      if FieldbyName('FIM').AsDateTime <= tdata1 then //
      begin
        delete;
        continue;
      end;
      next;
    end;
  end;
  result := PeriodosAfastados;
end;

function TAtualizaFolha_Cliente.TabelaPeriodosAfastadosExtendida(tdata1,
  tdata2: TDateTime; tcod: string): TAdoDataSet;
var
  PeriodosAfastados: TAdoDataSet;
begin
  PeriodosAfastados := TAdoDataSet.create(nil);
  with PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    Name := 'INICIO';
    DataType := ftDate;
  end;
  with PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    Name := 'FIM';
    DataType := ftDate;
  end;

  With PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    name := 'COD';
    DataType := ftString;
    Size := 4;
  end;
  With PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    name := 'ENT_TPSEFIP';
    DataType := ftString;
    Size := 2;
  end;
  With PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    name := 'SAI_TPSEFIP';
    DataType := ftString;
    Size := 2;
  end;
  With PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    name := 'DIAS_ATESTADO';
    DataType := ftInteger;
  end;
  With PeriodosAfastados.FieldDefs.AddFieldDef do
  begin
    name := 'DIAS_AFASTADO';
    DataType := ftInteger;
  end;

  PeriodosAfastados.CreateDataSet;

  // Pressuponho que o adotabsefip está filtrado para este trabalhador e não está vazio

  if (tcod <> '') then
  begin
    dmadofinan.AtualQuery('OBSSEFIP');
    dmadofinan.QrSEFIP.Filtered := false;
    dmadofinan.QrSEFIP.Filter := 'COD = ''' + tcod + '''';

    dmadofinan.QrSEFIP.Filtered := true;
  end;

  while not dmadofinan.QrSEFIP.eof do
  begin
    if not(PeriodosAfastados.State in [dsInsert]) then
    begin
      PeriodosAfastados.Insert;
      PeriodosAfastados.FieldbyName('COD').asString :=
        dmadofinan.QrSEFIP.FieldbyName('COD').asString;
    end;

    if trim(dmadofinan.QrSEFIP.FieldbyName('TIPO').asString) = 'E' then
    begin
      PeriodosAfastados.FieldbyName('ENT_TPSEFIP').asString :=
        dmadofinan.QrSEFIP.FieldbyName('TPSEFIP').asString;
      PeriodosAfastados.FieldbyName('FIM').AsDateTime :=
        dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime;
    end
    else if trim(dmadofinan.QrSEFIP.FieldbyName('TIPO').asString) = 'S' then
    begin
      PeriodosAfastados.FieldbyName('SAI_TPSEFIP').asString :=
        dmadofinan.QrSEFIP.FieldbyName('TPSEFIP').asString;
      PeriodosAfastados.FieldbyName('INICIO').AsDateTime :=
        dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime;

      PeriodosAfastados.FieldbyName('DIAS_ATESTADO').asInteger := 0;
      if (not dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').isnull) and
        (dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').AsDateTime >
        dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime) then
      begin
        PeriodosAfastados.FieldbyName('DIAS_ATESTADO').asInteger :=
          DaysBetween(dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').AsDateTime,
          dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime);

      end;

      PeriodosAfastados.Post;
    end;
    dmadofinan.QrSEFIP.next;
  end;
  if (PeriodosAfastados.State in [dsInsert]) then
    PeriodosAfastados.Post;

  if (PeriodosAfastados.RecordCount = 0) then
    exit;
  PeriodosAfastados.First;
  // ponha uma data absurdamente grande quando a data de volta não tiver sido determinadad
  with PeriodosAfastados do
  begin
    while not eof do
    begin

      if (FieldbyName('FIM').isnull) then
      begin
        edit;
        FieldbyName('FIM').AsDateTime := MaxDateTime; // tdataaquis + 1;
        Post;
      end;
      if FieldbyName('FIM').AsDateTime <= tdata1 then
      begin
        delete;
        continue;
      end;
      next;
    end;
  end;

  result := PeriodosAfastados;
end;

// ofinanthread := RunThread(SqlConnection1.Params,oListThread,oSqlString,ouddiretorio);
function TAtualizaFolha_Cliente.Algoritmo_NovaDataAquisicao
  (tdataaquis: TDateTime; tcod: string; tatual: TDateTime): TDateTime;

// Função dentro de função....
  function VerificaDatadeAquisicao(inicio, fim: TDateTime;
    PeriodosAfastados: TAdoDataSet): TAdoDataSet;
  var
    inicio_calc, fim_calc, dataafast_continuada: TDateTime;
    Dias: integer;
    NovaDataAquis: TAdoDataSet;
  begin

    NovaDataAquis := TAdoDataSet.create(nil);
    with NovaDataAquis.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO';
      DataType := ftDate;
    end;
    with NovaDataAquis.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM';
      DataType := ftDate;
    end;

    With NovaDataAquis.FieldDefs.AddFieldDef do
    begin
      name := 'COD';
      DataType := ftString;
      Size := 4;
    end;
    With NovaDataAquis.FieldDefs.AddFieldDef do
    begin
      name := 'DIAS';
      DataType := ftInteger;
    end;
    With NovaDataAquis.FieldDefs.AddFieldDef do
    begin
      name := 'DATARETORNO';
      DataType := ftDate;
    end;
    With NovaDataAquis.FieldDefs.AddFieldDef do
    begin
      name := 'DATAGOZO';
      DataType := ftDate;
    end;

    NovaDataAquis.CreateDataSet;

    with PeriodosAfastados do
    begin
      First;
      while not eof do
      begin

        if FieldbyName('FIM').AsDateTime <= inicio then
        begin
          delete;
          continue;
        end;
        next;
      end;
    end;

    PeriodosAfastados.Filter := 'FIM >= #' + formatDateTime('dd/mm/yyyy',
      inicio) + '#) ';
    PeriodosAfastados.Sort := 'INICIO';
    PeriodosAfastados.First;
    Dias := 0;
    dataafast_continuada := 0;
    with PeriodosAfastados do
    begin
      while not eof and (Dias <= 180) and
        (FieldbyName('INICIO').AsDateTime < fim) do
      begin
        if (dataafast_continuada <> 0) and
          (DaysBetween(dataafast_continuada, FieldbyName('INICIO')
          .AsDateTime) > 2) then
        begin
          Dias := 0;
        end;
        if (FieldbyName('INICIO').AsDateTime >= fim) then
        begin
          next;
          continue;
        end;
        if FieldbyName('INICIO').AsDateTime < inicio then
        begin
          inicio_calc := inicio;
        end
        else
          inicio_calc := FieldbyName('INICIO').AsDateTime;

        if FieldbyName('FIM').AsDateTime > fim then
        begin
          fim_calc := fim;
        end
        else
          fim_calc := FieldbyName('FIM').AsDateTime;

        Dias := Dias + DaysBetween(inicio_calc, fim_calc) + 1;
        Dias := Dias - FieldbyName('DIAS_ATESTADO').asInteger;
        if (Dias > 180) then
        begin
          // perdeu este periodo aquisitivo
          // definir novo periodo aquisitivo
          NovaDataAquis.Insert;
          NovaDataAquis.FieldbyName('COD').asString :=
            FieldbyName('COD').asString;
          if (FieldbyName('FIM').AsDateTime <= fim) then
            NovaDataAquis.FieldbyName('INICIO').AsDateTime := FieldbyName('FIM')
              .AsDateTime + 1
          else
          begin
            if (formatDateTime('yyyy', FieldbyName('FIM').AsDateTime)
              = formatDateTime('yyyy', MaxDateTime)) then
            begin
              NovaDataAquis.FieldbyName('INICIO').AsDateTime := MaxDateTime;
              // fim + 1
              NovaDataAquis.FieldbyName('FIM').AsDateTime := MaxDateTime;
            end
            else
              NovaDataAquis.FieldbyName('INICIO').AsDateTime :=
                FieldbyName('FIM').AsDateTime + 1;
          end;
          // NovaDataAquis.FieldbyName('FIM').AsDateTime :=
          // UmAnoAMais(NovaDataAquis.FieldbyName('INICIO')
          // .AsDateTime) - 1;
          NovaDataAquis.FieldbyName('DIAS').asInteger := Dias;
          if (formatDateTime('yyyy', FieldbyName('FIM').AsDateTime) <>
            formatDateTime('yyyy', MaxDateTime)) then
          begin
            NovaDataAquis.FieldbyName('DATARETORNO').AsDateTime :=
              (FieldbyName('FIM').AsDateTime) + 1;
            NovaDataAquis.FieldbyName('FIM').AsDateTime :=
              UmAnoAMais(NovaDataAquis.FieldbyName('INICIO').AsDateTime) - 1;

          end;

          NovaDataAquis.Post;
        end
        else
        begin
          dataafast_continuada := fim_calc;
        end;

        next;
      end;
    end;
    result := NovaDataAquis;
  end;

/// / FINAL FUNCAO DENTRO DE FUNÇÂO....
///
var
  aquis_ini: TDateTime;
  PeriodosAfastados: TAdoDataSet;
  inicio_calc, fim_calc: TDateTime;
  Dias: integer;
  adoNovoPeriodo: TAdoDataSet;
  ret: boolean;
begin

  result := tdataaquis;
  aquis_ini := UmAnoAMenos(tdataaquis);
  PeriodosAfastados := TabelaPeriodosAfastadosExtendida(aquis_ini,
    tdataaquis, '');
  {
    PeriodosAfastados := TAdoDataSet.Create(nil);
    with PeriodosAfastados.FieldDefs.AddFieldDef do
    begin
    Name := 'INICIO';
    DataType := ftDate;
    end;
    with PeriodosAfastados.FieldDefs.AddFieldDef do
    begin
    Name := 'FIM';
    DataType := ftDate;
    end;

    With PeriodosAfastados.FieldDefs.AddFieldDef do
    begin
    name := 'COD';
    DataType := ftString;
    Size := 4;
    end;
    With PeriodosAfastados.FieldDefs.AddFieldDef do
    begin
    name := 'ENT_TPSEFIP';
    DataType := ftString;
    Size := 2;
    end;
    With PeriodosAfastados.FieldDefs.AddFieldDef do
    begin
    name := 'SAI_TPSEFIP';
    DataType := ftString;
    Size := 2;
    end;
    With PeriodosAfastados.FieldDefs.AddFieldDef do
    begin
    name := 'DIAS_ATESTADO';
    DataType := ftInteger;
    end;

    PeriodosAfastados.CreateDataSet;

    // Pressuponho que o adotabsefip está filtrado para este trabalhador e não está vazio
    aquis_ini := UmAnoAMenos(tdataaquis);

    dmadofinan.AtualQuery('OBSSEFIP');


    dmadofinan.QrSEFIP.Filtered := true;
    while not dmadofinan.QrSEFIP.eof do
    begin
    if not(PeriodosAfastados.State in [dsInsert]) then
    begin
    PeriodosAfastados.Insert;
    PeriodosAfastados.FieldbyName('COD').asString :=
    dmadofinan.QrSEFIP.FieldbyName('COD').asString;
    end;

    if trim(dmadofinan.QrSEFIP.FieldbyName('TIPO').asString) = 'E' then
    begin
    PeriodosAfastados.FieldbyName('ENT_TPSEFIP').asString :=
    dmadofinan.QrSEFIP.FieldbyName('TPSEFIP').asString;
    PeriodosAfastados.FieldbyName('FIM').AsDateTime :=
    dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime;
    end
    else if trim(dmadofinan.QrSEFIP.FieldbyName('TIPO').asString) = 'S' then
    begin
    PeriodosAfastados.FieldbyName('SAI_TPSEFIP').asString :=
    dmadofinan.QrSEFIP.FieldbyName('TPSEFIP').asString;
    PeriodosAfastados.FieldbyName('INICIO').AsDateTime :=
    dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime;
    PeriodosAfastados.FieldbyName('DIAS_ATESTADO').asInteger := 0;
    if (not dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').isnull) and
    (dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').AsDateTime >
    dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime) then
    begin
    PeriodosAfastados.FieldbyName('DIAS_ATESTADO').asInteger :=
    DaysBetween(dmadofinan.QrSEFIP.FieldbyName('DATA_SAI').AsDateTime,
    dmadofinan.QrSEFIP.FieldbyName('DATA').AsDateTime);
    end;

    PeriodosAfastados.Post;
    end;
    dmadofinan.QrSEFIP.next;
    end;
    if (PeriodosAfastados.State in [dsInsert]) then
    PeriodosAfastados.Post;

    if (PeriodosAfastados.RecordCount = 0) then
    exit;
    PeriodosAfastados.First;
    // ponha uma data absurdamente grande quando a data de volta não tiver sido determinadad
    with PeriodosAfastados do
    begin
    while not eof do
    begin

    if (FieldbyName('FIM').isnull) then
    begin
    Edit;
    FieldbyName('FIM').AsDateTime := MaxDateTime; // tdataaquis + 1;
    Post;
    end;
    if FieldbyName('FIM').AsDateTime <= aquis_ini then
    begin
    delete;
    continue;
    end;
    next;
    end;
    end;
  }
  adoNovoPeriodo := VerificaDatadeAquisicao(aquis_ini, tdataaquis,
    PeriodosAfastados);
  ret := true;
  if (adoNovoPeriodo.RecordCount > 0) and (tdataaquis < tatual) then
  begin

    if (adoNovoPeriodo.FieldbyName('DATARETORNO').isnull) then
    // significa que o periodo aquisivo foi perdido
    begin
      tdataaquis := UmAnoAMais(tdataaquis + 1) - 1;
      aquis_ini := UmAnoAMenos(tdataaquis);
    end
    else
    begin
      aquis_ini := adoNovoPeriodo.FieldbyName('INICIO').AsDateTime;
      tdataaquis := adoNovoPeriodo.FieldbyName('FIM').AsDateTime;
    end;

    while (adoNovoPeriodo.RecordCount > 0) do
    begin
      adoNovoPeriodo := VerificaDatadeAquisicao(aquis_ini, tdataaquis,
        PeriodosAfastados);
      if (adoNovoPeriodo.RecordCount > 0) then
      begin
        if (adoNovoPeriodo.FieldbyName('DATARETORNO').isnull) then
        // significa que o periodo aquisivo foi perdido
        begin
          tdataaquis := UmAnoAMais(tdataaquis + 1) - 1;
          aquis_ini := UmAnoAMenos(tdataaquis);
        end
        else
        begin
          aquis_ini := adoNovoPeriodo.FieldbyName('INICIO').AsDateTime;
          tdataaquis := adoNovoPeriodo.FieldbyName('FIM').AsDateTime;
        end;
        if (tdataaquis >= tatual) then
        begin
          break;
        end;
      end;
    end;

    result := tdataaquis;

  end;
end;

{
  function VerificaDatadeAquisicao(inicio, fim: TDateTime;
  PeriodosAfastados: TAdoDataSet): TAdoDataSet;
  var
  inicio_calc, fim_calc: TDateTime;
  Dias: integer;
  NovaDataAquis: TAdoDataSet;
  begin

  NovaDataAquis := TAdoDataSet.Create(nil);
  with NovaDataAquis.FieldDefs.AddFieldDef do
  begin
  Name := 'INICIO';
  DataType := ftDate;
  end;
  with NovaDataAquis.FieldDefs.AddFieldDef do
  begin
  Name := 'FIM';
  DataType := ftDate;
  end;

  With NovaDataAquis.FieldDefs.AddFieldDef do
  begin
  name := 'COD';
  DataType := ftString;
  Size := 4;
  end;
  With NovaDataAquis.FieldDefs.AddFieldDef do
  begin
  name := 'DIAS';
  DataType := ftInteger;
  end;
  With NovaDataAquis.FieldDefs.AddFieldDef do
  begin
  name := 'DATARETORNO';
  DataType := ftDate;
  end;
  NovaDataAquis.CreateDataSet;

  PeriodosAfastados.Filter := 'FIM >= #' + formatDateTime('dd/mm/yyyy',
  inicio) + '#) ';
  PeriodosAfastados.Sort := 'INICIO';
  PeriodosAfastados.First;

  with PeriodosAfastados do
  begin
  while not eof do
  begin
  if (FieldbyName('INICIO').AsDateTime >= fim) then
  begin
  next;
  continue;
  end;
  if FieldbyName('INICIO').AsDateTime < inicio then
  begin
  inicio_calc := inicio;
  end
  else
  inicio_calc := FieldbyName('INICIO').AsDateTime;

  if FieldbyName('FIM').AsDateTime > fim then
  begin
  fim_calc := fim;
  end
  else
  fim_calc := FieldbyName('FIM').AsDateTime;

  Dias := DaysBetween(inicio_calc, fim_calc);
  if (Dias > 180) then
  begin
  // perdeu este periodo aquisitivo
  NovaDataAquis.Insert;
  NovaDataAquis.FieldbyName('COD').asString :=
  FieldbyName('COD').asString;
  if (FieldbyName('FIM').AsDateTime <= fim) then
  NovaDataAquis.FieldbyName('INICIO').AsDateTime :=
  (FieldbyName('FIM').AsDateTime + 1);
  NovaDataAquis.FieldbyName('FIM').AsDateTime :=
  UmAnoAMais(NovaDataAquis.FieldbyName('INICIO').AsDateTime) + 1;
  NovaDataAquis.FieldbyName('DIAS').asInteger := Dias;
  NovaDataAquis.FieldbyName('DATARETORNO').AsDateTime :=
  (FieldbyName('FIM').AsDateTime + 1);
  end;
  next;
  end;
  end;
  result := NovaDataAquis;
  end;
}
function TAtualizaFolha_Cliente.AtiveCltPonto(inicio, fim: TDateTime): boolean;
// TCltPOntoThread;
var
  oListPonto: TList;
  str: string;
  i: integer;
  // ocltpontothread: TCltPOntoThread;
  ano, mes, dia: word;
begin

  { oListPonto := Peg_Ponto_LongoPeriodo(inicio, fim);
    if oListPonto.Count = 0 then
    exit;

    str := 'SELECT * FROM CLTPONTO WHERE  (TIPOMOV = ''D'') AND ' +
    ' (DATA >= CTOD(''' + formatDateTime('mm/dd/yyyy', TObjPonto(oListPonto[0])
    .semana) + ''')) AND ' + ' (DATA <= CTOD(''' + formatDateTime('mm/dd/yyyy',
    TObjPonto(oListPonto[oListPonto.Count - 1]).semana) + ''')) ' +
    ' ORDER BY TRAB,DATA';

    adocltponto := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',adocltponto); }
  str := 'SELECT obssefip.cod as COD_MOV,' +
    ' tabsefip.tipo, obssefip.data as data_mov, obssefip.tpsefip, obssefip.entsaisefi ,'
    + 'obssefip.data_sai,obssefip.num_prev ' + ' FROM  obssefip, tabsefip ' +
    ' WHERE   (obssefip.tpsefip = tabsefip.cod) AND ' +
    ' (substr(dtos(obssefip.DATA), 1, 6) <= ''' + formatDateTime('yyyymm', fim)
    + ''') ' + ' ORDER BY cod_mov, data_mov DESC,tipo ';
  adoSEFIP := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoSEFIP);

end;

{
  function TAtualizaFolha_Cliente.CalcInss(tdata: TDateTime;
  tvalor: double): double;
  var
  // tdataatual : TDateTime;
  // tactive : boolean;
  valormax, taxamax: double;
  begin
  result := 0;
  with adoTabInss do
  begin
  if Active = false then
  Active := true;
  First;
  while not eof and
  (formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime) >
  formatDateTime('yyyymm', tdata)) do
  next;
  // encontrada a data de menor nivel possiciona no registro 1. dessa data
  // tdataatual := FieldbyName('DATA').asDateTime;
  valormax := 0;
  taxamax := 0;
  while ((not eof) and (result = 0) and (formatDateTime('yyyymm', tdata) >=
  formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime))) do
  begin
  if (FieldbyName('VALOR1').asFloat <= tvalor) and
  (FieldbyName('VALOR2').asFloat >= tvalor) then
  begin
  result := ((FieldbyName('TAXA').asFloat / 100) * tvalor);

  end
  else
  begin
  valormax := FieldbyName('VALOR2').asFloat;
  taxamax := FieldbyName('TAXA').asFloat;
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

}
function TAtualizaFolha_Cliente.CalcInss(tdata: TDateTime;
  tvalor: double): double;
var
  datasai: TDateTime;
  // tactive : boolean;
  valormax, taxamax: double;
begin
  result := 0;
   if  (formatDateTime('yyyymm', tdata) > '202002') then
   begin
      result := CalcInssProgressivo(tdata,tvalor);
      exit;
   end;
  with adoTabInss do
  begin
    if Active = false then
      Active := true;
    First;
    while not eof and (formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)
      > formatDateTime('yyyymm', tdata)) do
      next;
    datasai := FieldbyName('DATA').AsDateTime;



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
  // CalcInssProgressivo UTIZIDDO A PARTIR DE 01/03/2020
function TAtualizaFolha_Cliente.CalcInssProgressivo(tdata: TDateTime;
  tvalor: double): double;
var
  datasai: TDateTime;
  // tactive : boolean;
  valorant2, taxamax: double;
   tabela_progressiva : TList;
   obj : TinssProg;
   i: integer;
begin

   tabela_progressiva := Tlist.Create();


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



    valorant2 := 0;
    taxamax := 0;
    while ((not eof) and (result = 0) and (formatDateTime('yyyymm', tdata) >=
      formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)) and
      (datasai = FieldbyName('DATA').AsDateTime)) do
    begin
      if (FieldbyName('VALOR1').asFloat <= tvalor) and
        (FieldbyName('VALOR2').asFloat >= tvalor) then
      begin
          obj := TinssProg.Create;
        obj.taxa := FieldbyName('TAXA').asFloat;
        obj.difsalario :=  tvalor - valorant2;
        tabela_progressiva.Add(obj);
        break;
      end
      else
      begin
        obj := TinssProg.Create;
        obj.taxa := FieldbyName('TAXA').asFloat;
        obj.difsalario :=  FieldbyName('VALOR2').asFloat - valorant2;
        tabela_progressiva.Add(obj);
        valorant2 := FieldbyName('VALOR2').asFloat;
      end;
      next;
    end;
    for I := 0 to tabela_progressiva.Count - 1 do
    begin
      obj := tabela_progressiva[i];
      result := result + ((obj.taxa / 100) * obj.difsalario);
    end;
    // no INSS quando alcanÇar
    if (result <> 0) and (formatDateTime('yyyymm', tdata) > '200203') then
    begin
      result := ptTruncRound(result, 2);
    end;


  end;

end;








function TAtualizaFolha_Cliente.Calc_SalFAm(tdata: TDateTime; tvalor: double;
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

function TAtualizaFolha_Cliente.SepareDomFer(vlr: double; tcod: string;
  tinicio, tfim: TDate): TobjSepareDOM_FER;
var
  j, ind_tab, tam: integer;
  oCodigo: TCLTCodigo;
  ocltponto: TAdoDataSet;
  oListPonto: TList;
  dataponto: TDate;
  // tcod : string;
  oponto: TObjPonto;
  i, ilistponto: integer;
  str, campo: string;

begin
  result := TobjSepareDOM_FER.create;
  ocltponto := TAdoDataSet.create(self);
  oListPonto := Peg_Ponto_LongoPeriodo(tinicio, tfim);
  if oListPonto.Count = 0 then
    exit;
  ilistponto := 0;
  str := 'SELECT * FROM CLTPONTO WHERE  (TIPOMOV = ''D'') AND ' + ' (TRAB = '''
    + tcod + ''') AND ' + ' (DATA >= CTOD(''' + formatDateTime('mm/dd/yyyy',
    TObjPonto(oListPonto[0]).semana) + ''')) AND ' + ' (DATA <= CTOD(''' +
    formatDateTime('mm/dd/yyyy', TObjPonto(oListPonto[oListPonto.Count - 1])
    .semana) + ''')) ' + ' ORDER BY DATA';
  ocltponto := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', ocltponto);
  with ocltponto do
    while not eof do
    begin
      dataponto := 0;
      for i := ilistponto to oListPonto.Count - 1 do
      begin
        if (TObjPonto(oListPonto[i]).semana = FieldbyName('DATA').AsDateTime)
        then
        begin
          ilistponto := i;
          dataponto := FieldbyName('DATA').AsDateTime;
          break;
        end;
      end;
      if dataponto = 0 then
      begin
        next;
        continue;
      end;
      oponto := TObjPonto(oListPonto[ilistponto]);
      while not eof and (dataponto = FieldbyName('DATA').AsDateTime) do
      begin
        for j := oponto.DiaInicial to oponto.DiaFinal do
        begin
          campo := 'DIA' + trim(inttostr(j));
          if trim(FieldbyName(campo).asString) = '' then
            continue;
          ind_tab := TABCODIGo.IndexOf(FieldbyName(campo).asString);
          if ind_tab = -1 then
          begin
            ShowMessage('Tabela de Codigo Incoerente :' + FieldbyName(campo)
              .asString);
            continue;
          end;
          oCodigo := TCLTCodigo(TABCODIGo.Objects[ind_tab]);
          if (oCodigo.HorasFe > 0) then
          begin
            if UpperCase(copy(oCodigo.INDCod, 1, 1)) = 'D' then
              result.horas_dom := result.horas_dom + oCodigo.HorasFe
            else if UpperCase(copy(oCodigo.INDCod, 1, 1)) = 'F' then
              result.horas_fer := result.horas_fer + oCodigo.HorasFe
          end;
        end;
        next;

      end;

    end;

  if (result.horas_dom = 0) and (result.horas_fer = 0) then
    exit
  else if (result.horas_dom <> 0) and (result.horas_fer = 0) then
    result.vlr_dom := vlr
  else if (result.horas_dom = 0) and (result.horas_fer <> 0) then
    result.vlr_fer := vlr
  else
  begin
    result.vlr_dom :=
      ptRound((result.horas_dom / (result.horas_dom + result.horas_fer))
      * vlr, 2);
    result.vlr_fer := vlr - result.vlr_dom;
  end;

end;

function TAtualizaFolha_Cliente.PesquiseFerias(tdata: TDate): TAdoDataSet;
var
  i: integer;
  fator, tvlrferias, fator2, tvlrferias2, sobra: double;
  pesqadocltferias: TAdoDataSet;
  strferias: string;
  diasnomes, diastotal: integer;
begin
  strferias := 'SELECT  cod,gozo_ini,gozo_fim,  (vlr +tercvlr) as VlrFerias ' +
    ' FROM            ferias ' +
    '  WHERE        (substr(dtos(gozo_ini), 1, 6) = ''' +
    formatDateTime('yyyymm', tdata) +
    ''') or    (substr(dtos(gozo_fim), 1, 6) = ''' + formatDateTime('yyyymm',
    tdata) + ''') ';

  pesqadocltferias := TAdoDataSet.create(self);
  pesqadocltferias := DevolveQuery(strferias, dmadofinan.PATH_TRABALHO, '',
    pesqadocltferias);
  pesqadocltferias.First;
  with pesqadocltferias do
    while not pesqadocltferias.eof do
    begin
      if (formatDateTime('yyyymm', FieldbyName('GOZO_INI').AsDateTime)
        = formatDateTime('yyyymm', tdata)) and
        (formatDateTime('yyyymm', FieldbyName('GOZO_FIM').AsDateTime)
        = formatDateTime('yyyymm', tdata)) then
      begin
        next;
        continue; // o valor das ferias não precisa ser mexido

      end
      else
      begin
        if (formatDateTime('yyyymm', FieldbyName('GOZO_INI').AsDateTime)
          = formatDateTime('yyyymm', tdata)) then
          diasnomes := DaysBetween(tdata, FieldbyName('GOZO_INI')
            .AsDateTime) + 1
        else
          diasnomes := DaysBetween(FieldbyName('GOZO_FIM').AsDateTime,
            PrimeiroDiaMes(tdata)) + 1;

        diastotal := DaysBetween(FieldbyName('GOZO_FIM').AsDateTime,
          FieldbyName('GOZO_INI').AsDateTime) + 1;
        fator := diasnomes / diastotal;

        fator2 := (diastotal - diasnomes) / diastotal;

        tvlrferias := ptRound(fator * FieldbyName('VlrFerias').asFloat, 2);
        tvlrferias2 := ptRound(fator2 * FieldbyName('VlrFerias').asFloat, 2);
        sobra := FieldbyName('VlrFerias').asFloat - (tvlrferias + tvlrferias2);
        if (sobra <> 0.0) then
        begin
          if (fator > fator2) then
          begin
            tvlrferias := tvlrferias + sobra;
            sobra := 0;
          end;
          if (fator = fator2) then
          begin
            if (formatDateTime('yyyymm', FieldbyName('GOZO_INI').AsDateTime)
              = formatDateTime('yyyymm', tdata)) then
              tvlrferias := tvlrferias + sobra;
            sobra := 0;
          end;
        end;
        try
          edit;
          FieldbyName('VlrFerias').Value := tvlrferias;
          Post;
        except
          ShowMessage('Erro Linha 276');
        end;

      end;
      next;
    end;
  pesqadocltferias.First;
  result := pesqadocltferias;
end;

{ tam  := Length(ponto);
  j := 1;
  while j < tam do
  begin
  ind_tab := TABCODIGo.IndexOf(copy(ponto,j,2));
  if ind_tab = -1 then
  continue;
  oCodigo := TCLTCodigo(TABCODIGo.Objects[ind_tab]);
  if (oCodigo.Horas100 > 0) then
  begin
  if uppercase(copy(oCodigo.DESCCod,1,1)) = 'D' then
  result.horas_dom := result.horas_dom + oCodigo.Horas100
  else if uppercase(copy(oCodigo.DESCCod,1,1)) = 'F' then
  result.horas_fer := result.horas_fer + oCodigo.Horas100
  end;
  j := j + 2;
  end;
  {
  function TAtualizaFolha_Cliente.Calcule_HorasNoturna(tinicio, tfim: TDateTime;
  tcod: string): TDiaCodigo;
  var
  ocltponto: TAdoDataSet;
  str: string;
  dataponto, fim_ponto: TDateTime;
  j, i, DiaInicial, ilistponto: integer;
  oListPonto: TList;
  oponto: TObjPonto;
  campo: string;
  ind_tab: integer;
  oCodigo: TCLTCodigo;
  desconta_remun: boolean;
  DiaCodigo: TDiaCodigo;

  vet_Sabado: TStringList;
  begin

  DiaCodigo := TDiaCodigo.create;
  with DiaCodigo do
  begin
  SetLength(VetCod, 1);
  VetCod[0] := '  ';
  Diarias := 0;
  Horas_Extra := 0;
  Diarias_ADC := 0;
  GRATIF_ADC := 0;
  Horas_ExtraN := 0;
  Horas_FEN := 0;
  end;
  result := DiaCodigo;
  ocltponto := TAdoDataSet.create(self);
  oListPonto := Peg_Ponto_LongoPeriodo(tinicio, tfim);
  if oListPonto.Count = 0 then
  exit;

  str := 'SELECT * FROM CLTPONTO WHERE  (TIPOMOV = ''D'') AND ' + ' (TRAB = '''
  + tcod + ''') AND ' + ' (DATA >= CTOD(''' + formatDateTime('mm/dd/yyyy',
  TObjPonto(oListPonto[0]).semana) + ''')) AND ' + ' (DATA <= CTOD(''' +
  formatDateTime('mm/dd/yyyy', TObjPonto(oListPonto[oListPonto.Count - 1])
  .semana) + ''')) ' + ' ORDER BY DATA';
  ocltponto := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', ocltponto);

  // adocltponto.Filter := 'TRAB = '''  +tcod + '''';
  // adocltponto.Filtered := true;
  ilistponto := 0;
  vet_Sabado := TStringList.create;
  for i := 1 to 4 do
  vet_Sabado.add(' ' + inttostr(i));
  for i := 1 to 9 do
  vet_Sabado.add('.' + inttostr(i));

  with ocltponto do
  while not eof do
  begin
  dataponto := 0;
  for i := ilistponto to oListPonto.Count - 1 do
  begin
  if (TObjPonto(oListPonto[i]).semana = FieldbyName('DATA').AsDateTime)
  then
  begin
  ilistponto := i;
  dataponto := FieldbyName('DATA').AsDateTime;
  break;
  end;
  end;
  if dataponto = 0 then
  begin
  next;
  continue;
  end;
  oponto := TObjPonto(oListPonto[ilistponto]);
  while not eof and (dataponto = FieldbyName('DATA').AsDateTime) do
  begin
  for j := oponto.DiaInicial to oponto.DiaFinal do
  begin
  campo := 'DIA' + trim(inttostr(j));
  if trim(FieldbyName(campo).asString) = '' then
  continue;
  ind_tab := TABCODIGo.IndexOf(FieldbyName(campo).asString);
  if ind_tab = -1 then
  begin
  ShowMessage('Tabela de Codigo Incoerente :' +
  FieldbyName(campo).asString);
  continue;
  end;
  oCodigo := TCLTCodigo(TABCODIGo.Objects[ind_tab]);

  if oCodigo.INDCod = 'FI' then
  begin
  // oTrab.Vet7.FI := oTrab.Vet7.FI + 1;
  desconta_remun := true;

  end;
  if trim(oCodigo.INDCod) = 'A' then
  begin

  // oTrab.Vet7.Doenca := oTrab.Vet7.Doenca + 1;

  end;
  if oCodigo.INDCod = 'FE' then
  begin
  // oTrab.Vet7.FE := oTrab.Vet7.FE + 1;
  if (oponto.temDomingo) and (j = oponto.IndDomingo) then
  desconta_remun := true;

  end;

  // horario normal

  if oCodigo.Diarias > 0 then
  begin

  if (fim < strtodate('01/01/2012')) then
  begin

  if (oponto.IndDomingo = j) and
  (oCodigo.Horas_Efetivas > 0) then
  begin
  // CodGLeba.HorasFe := CodGLeba.HorasFe + oCodigo.Diarias;
  DiaCodigo.Horas_Extra := DiaCodigo.Horas_Extra +
  oCodigo.Diarias;
  if (FieldbyName('NOTURNO').asString = 'X') then
  begin
  // CodGLeba.HorasFeN := CodGLeba.HorasFeN + oCodigo.Diarias;
  DiaCodigo.Horas_ExtraN := DiaCodigo.Horas_ExtraN
  + oCodigo.Diarias;
  end;
  end
  else // caso de sabado
  if ((oponto.IndDomingo - 1) = j) and
  (vet_Sabado.IndexOf(oCodigo.INDCod) <> -1) then
  begin
  // CodGLeba.Diarias := CodGLeba.Diarias + ( oCodigo.Diarias * 2);
  DiaCodigo.Diarias := DiaCodigo.Diarias +
  (oCodigo.Diarias * 2);
  if (FieldbyName('NOTURNO').asString = 'X') then
  begin
  // CodGLeba.DiariasN := CodGLeba.DiariasN + ( oCodigo.Diarias * 2);
  DiaCodigo.DiariasN := DiaCodigo.DiariasN +
  (oCodigo.Diarias * 2);

  end;
  end
  else
  begin
  // CodGLeba.Diarias := CodGLeba.Diarias + oCodigo.Diarias;
  DiaCodigo.Diarias := DiaCodigo.Diarias +
  oCodigo.Diarias;
  if (FieldbyName('NOTURNO').asString = 'X') then
  begin
  // CodGLeba.DiariasN := CodGLeba.DiariasN + oCodigo.Diarias;
  DiaCodigo.DiariasN := DiaCodigo.DiariasN +
  oCodigo.Diarias;
  end;
  end;
  end
  else
  begin

  if ((oponto.IndDomingo - 1) = j) and
  (vet_Sabado.IndexOf(oCodigo.INDCod) <> -1) then
  begin
  DiaCodigo.Diarias := DiaCodigo.Diarias +
  (oCodigo.Diarias * 2);
  if (FieldbyName('NOTURNO').asString = 'X') then
  begin
  DiaCodigo.DiariasN := DiaCodigo.DiariasN +
  (oCodigo.Diarias * 2);

  end;
  end
  else
  begin
  // CodGLeba.Diarias := CodGLeba.Diarias + oCodigo.Diarias;
  DiaCodigo.Diarias := DiaCodigo.Diarias +
  oCodigo.Diarias;
  if (FieldbyName('NOTURNO').asString = 'X') then
  begin
  // CodGLeba.DiariasN := CodGLeba.DiariasN + oCodigo.Diarias;
  DiaCodigo.DiariasN := DiaCodigo.DiariasN +
  oCodigo.Diarias;
  end;
  end;
  end;
  end;
  if oCodigo.HorasFe > 0 then
  begin
  // CodGLeba.HorasFe := CodGLeba.HorasFe + oCodigo.HorasFe;
  DiaCodigo.Horas_FE := DiaCodigo.Horas_FE + oCodigo.HorasFe;
  if (trim(FieldbyName('NOTURNO').asString) = 'X') then
  begin
  // CodGLeba.HorasFeN := CodGLeba.HorasFeN + oCodigo.HorasFe;
  DiaCodigo.Horas_FEN := DiaCodigo.Horas_FEN +
  oCodigo.HorasFe;

  end;
  end;
  if oCodigo.Horas50 > 0 then
  begin
  DiaCodigo.Horas_Extra := DiaCodigo.Horas_Extra +
  oCodigo.Horas50;
  if (trim(FieldbyName('NOTURNO').asString) = 'X') then
  begin
  DiaCodigo.Horas_ExtraN := DiaCodigo.Horas_ExtraN +
  oCodigo.Horas50;
  end;
  end;

  { if oCodigo.Horas50 > 0 then
  begin
  CodGLeba.Horas50 := CodGLeba.Horas50 + oCodigo.Horas50;
  if (trim(FieldbyName('NOTURNO').AsString) = 'X') then
  begin
  CodGLeba.Horas50N := CodGLeba.Horas50N + oCodigo.Horas50;
  end;
  end;
  if (fim < strtodate('01/01/2012')) then
  begin

  if oCodigo.Horas100 > 0 then
  begin
  CodGLeba.Horas100 := CodGLeba.Horas100 + oCodigo.Horas100;

  //DiaCodigo.Horas_extra := DiaCodigo.Horas_Extra + oCodigo.Horas100;
  end;
  end; }
// HORAS EFETIVAMENTE TRABALHADAS

{ if oCodigo.Horas_Efetivas > 0 then
  begin
  if ((oPonto.IndDomingo -1 ) = j) and (trim(ocodigo.indcod) = 'X') then
  begin
  // CodGLeba.Horas_Efetivas := CodGLeba.Horas_Efetivas + (oCodigo.Horas_Efetivas/2);
  if (indgratif > -1) then
  begin
  // CodGLeba.Diarias_ADC := CodGLeba.Diarias_ADC   + ( (oCodigo.Horas_Efetivas/2) * (ogratifica.perc_diaria/100));
  DiaCodigo.Diarias_ADC := DiaCodigo.Diarias_ADC + ( (oCodigo.Horas_Efetivas/2) *  (ogratifica.perc_diaria/100));
  end;
  end
  else
  begin
  if (indgratif > -1) then
  begin
  //CodGLeba.Diarias_ADC := CodGLeba.Diarias_ADC   + ( oCodigo.Horas_Efetivas * (ogratifica.perc_diaria/100));
  DiaCodigo.Diarias_ADC := DiaCodigo.Diarias_ADC + ( oCodigo.Horas_Efetivas *  (ogratifica.perc_diaria/100));
  end;
  // CodGLeba.Horas_Efetivas := CodGLeba.Horas_Efetivas + oCodigo.Horas_Efetivas;
  end;
  end;
}
// gratificação por lançamento simples  (quantidade informada x preço)
// ovet3.Dados[j-1] := DiaCodigo;
// end;

// oGleba.Semana[i] := CodGleba;
// oTRab.Vet2.Objects[ind_Gleba] := TObjGleba(oGleba);
// next;
// end;
// end;

// result := DiaCodigo;
// adocltponto.Filtered := false;
// ocltponto.Next;
// ocltponto.Destroy;
// end;


// end;

function TAtualizaFolha_Cliente.FaltasInJustificadas(inicio, fim: TDateTime;
  ttrab: string): integer;
  function DevolveFaltas(tponto: string): integer;
  var
    i: integer;
    cont: integer;
  begin
    result := 0;
    tponto := trim(tponto);
    cont := Length(tponto);
    i := 1;
    while i < cont do
    begin
      if copy(tponto, i, 2) = 'FI' then
        inc(result);
      inc(i, 2);
    end;

  end;

var
  // indice_inicio, indice_fim: integer;
  // ocltponto: TAdoDataSet;
  str: string;
  dataponto, fim_ponto: TDateTime;
  j, DiaInicial, ilistponto: integer;
  oListPonto: TList;
  oponto: TObjPonto;
  ocltponto: TAdoDataSet;
  campo: string;
  ind_tab: integer;
  oCodigo: TCLTCodigo;
  desconta_remun: boolean;
  DiaCodigo: TDiaCodigo;
  vet_Sabado: TStringList;

  // adofolha : TAdoDataSet;
  i: integer;
  aa, mm, dd: word;
  faltasper: integer;
  tret: boolean;
begin
  result := 0;

  i := dmadofinan.AtualizaQueries.IndexOf('NOVACLTFOLHA');
  if TAtualizaQueries(dmadofinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(dmadofinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(dmadofinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(TRAB = ''' + ttrab + ''') AND (FALTAS <> 0) AND ' +
      ' (DATA >= #' + formatDateTime('dd/mm/yyyy', inicio) + '#) AND ' +
      ' (DATA <= #' + formatDateTime('dd/mm/yyyy', fim) + '#) ';
    Filtered := true;
    while not eof do
    begin
      tret := false;
      if formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)
        = formatDateTime('yyyymm', inicio) then
      begin
        decodedate(inicio, aa, mm, dd);
        faltasper := DevolveFaltas(copy(FieldbyName('PONTO').asString,
          (dd * 2) - 1));
        result := result + faltasper;
        tret := true;
      end;
      if formatDateTime('yyyymm', FieldbyName('DATA').AsDateTime)
        = formatDateTime('yyyymm', fim) then
      begin
        decodedate(inicio, aa, mm, dd);
        faltasper := DevolveFaltas(copy(FieldbyName('PONTO').asString, 1,
          (dd * 2)));
        result := result + faltasper;
        tret := true;
      end;
      if not tret then
        result := result + FieldbyName('FALTAS').asInteger;
      next;
    end;

    Filtered := false;
  end;
  

end;

function TAtualizaFolha_Cliente.OldFaltasInJustificadas(inicio, fim: TDateTime;
  ttrab: string): integer;
var
  indice_inicio, indice_fim: integer;
  str: string;
  // dataponto, fim_ponto: TDateTime;
  // j, i, DiaInicial, ilistponto: integer;
  ano, mes, dia: word;
  adocltfolha: TAdoDataSet;
  ind1, ind2: integer;
begin
  adocltfolha := TAdoDataSet.create(self);
  result := 0;
  decodedate(inicio, ano, mes, dia);
  indice_inicio := (dia * 2) - 1;
  decodedate(fim, ano, mes, dia);
  indice_fim := (dia * 2) - 1;
  str := 'SELECT DATA,TRAB,PONTO FROM NOVACLTFOLHA as CLTFOLHA WHERE (SUBS(DTOS(DATA),1,6) >= '''
    + formatDateTime('YYYYMM', inicio) + ''') AND  ' +
    ' (SUBS(DTOS(DATA),1,6) <= ''' + formatDateTime('YYYYMM', fim) +
    ''') AND  (TRAB = ''' + ttrab + ''') ' +
    ' AND (ALLTRIM(PONTO) <> '''')  AND (TIPO = ''D'')';
  adocltfolha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltfolha);

  with adocltfolha do
  begin
    while not eof do
    begin
      ind1 := 0;
      ind2 := 0;
      if (formatDateTime('YYYYMM', FieldbyName('DATA').AsDateTime)
        = formatDateTime('YYYYMM', inicio)) then
      begin
        ind1 := indice_inicio;
        ind2 := 0;
      end
      else if (formatDateTime('YYYYMM', FieldbyName('DATA').AsDateTime)
        = formatDateTime('YYYYMM', fim)) then
      begin
        ind1 := 0;
        ind2 := indice_fim;
      end;
      result := result + PegCodigoPOnto(ind1, ind2,
        FieldbyName('PONTO').asString, 'FI');
      result := result + PegCodigoPOnto(ind1, ind2,
        FieldbyName('PONTO').asString, 'AP');
      result := result + PegCodigoPOnto(ind1, ind2,
        FieldbyName('PONTO').asString, 'AD');
      result := result + PegCodigoPOnto(ind1, ind2,
        FieldbyName('PONTO').asString, 'AT');
      result := result + PegCodigoPOnto(ind1, ind2,
        FieldbyName('PONTO').asString, 'AI');
      result := result + PegCodigoPOnto(ind1, ind2,
        FieldbyName('PONTO').asString, '  ');
      next;
    end;

  end;

end;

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

end;

function DtaPagQuinzena(tdata: TDateTime): TDateTime;
var
  tret: boolean;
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

function TAtualizaFolha_Cliente.TesteAdiantamento(inicio, fim: TDate): boolean;
var
  adoadiantteste: TAdoDataSet;
  tlit, str: string;
begin
  adoadiantteste := TAdoDataSet.create(self);
  tlit := '';
  result := true;
  str := 'select data, sum(adiant) totadiant from cltadian WHERE DATA BETWEEN '
    + ' CTOD(''' + formatDateTime('mm/dd/yyyy', inicio) + ''') AND  ' +
    'CTOD(''' + formatDateTime('mm/dd/yyyy', fim) + ''') ';
  adoadiantteste := DevolveQuery(str, dircampotrabalho, '', adoadiantteste);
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

end;

function TAtualizaFolha_Cliente.PegSalarioContribui(tcod: string;
  tdata: TDateTime; tsal, tinss: double): TFerias;
var
  adoFerias: TAdoDataSet;
  str: string;
  serverclass: TServerMethods1Client;
begin
  result := TFerias.create;
  result.VALOR := 0;

  adoFerias := TAdoDataSet.create(self);
  str := 'select * from ferias WHERE  ' + ' (substr(dtos(GOZO_INI), 1, 6) = '''
    + formatDateTime('yyyymm', tdata) + ''') ' + ' AND COD = ''' + tcod + '''';

  adoFerias := DevolveQuery(str, dircampotrabalho, '', adoFerias);

  with adoFerias do
  begin
    if Active = false then
      Active := true;
    First;
    if not(eof = true) then
    begin
      if FieldbyName('VLR').isnull or FieldbyName('TERCVLR').isnull then
      begin
        ShowMessage('Necessário Abrir Browse Férias p/ Atualizar valores');

      end
      else
      begin
        result.VALOR := FieldbyName('VLR').asFloat +
          FieldbyName('TERCVLR').asFloat;
        result.INSS := CalcInss(tdata, result.VALOR + tsal) - tinss;
        result.FGTS := FieldbyName('FGTS').asFloat;
        result.SALFAM := FieldbyName('salfam').asFloat;
        result.EDUC := FieldbyName('EDUC').asFloat;
        result.TERC := FieldbyName('TERC').asFloat;
        edit;
        FieldbyName('INSS').asFloat := result.INSS;
        Post;
        str := ConstruaAlteracao(adoFerias, 'FERIAS', 'ID');
        if str <> '' then
        begin
          if (not dmadofinan.SqlConnection1.Connected) then
            dmadofinan.SqlConnection1.Connected := true;
          serverclass := TServerMethods1Client.create
            (dmadofinan.SqlConnection1.DBXConnection);
          try
            serverclass.AdoEdite(dmadofinan.UD_SERVER +
              dmadofinan.PATH_ESCRITOR, str);
          except
            ShowMessage('Problemas na Edição da tabela:FERIAS')
          end;
        end;
      end;
    end;
  end;

end;

function UmAnoAMais(tdata: TDateTime): TDateTime;
var
  dia, mes, ano: word;
begin
  decodedate(tdata, ano, mes, dia);
  inc(ano);
  if (mes = 02) and (dia = 29) then
  begin
    dia := 28;
  end;
  result := EncodeDate(ano, mes, dia)
end;

function UmAnoAMenos(tdata: TDateTime): TDateTime;
var
  dia, mes, ano: word;
begin
  decodedate(tdata, ano, mes, dia);
  DEC(ano);
  if (mes = 02) and (dia = 29) then
  begin
    dia := 28;
  end;
  result := EncodeDate(ano, mes, dia);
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

function TAtualizaFolha_Cliente.Calcule_NDiasGozodeFeriasnoPeriodo(tinicio,
  tfim: TDateTime; tcod: string): integer;
var
  tper_ini, tper_fim, ummesantes: TDateTime;
begin
  result := 0;
  ummesantes := PrimeiroDiaMes(tinicio);
  dmadofinan.AtualQuery('FERIAS');
  dmadofinan.qrFerias.Filter := '(COD = ''' + tcod + ''') AND ' +
    ' (GOZO_INI >= #' + formatDateTime('dd/mm/yyyy',
    PrimeiroDiaMes(ummesantes - 1)) + '#) ' + ' AND (GOZO_INI <= #' +
    formatDateTime('dd/mm/yyyy', ultimodiames(tfim)) + '#) ';
  dmadofinan.qrFerias.Filtered := true;
  with dmadofinan.qrFerias do
  begin
    while not eof do
    begin
      tper_ini := FieldbyName('GOZO_INI').AsDateTime;
      tper_fim := FieldbyName('GOZO_FIM').AsDateTime;
      if (tper_ini < ummesantes) then
      begin
        tper_ini := tinicio;
        if (tper_fim < ummesantes) then
        begin
          next;
          continue;
        end;
      end;
      if (tper_fim > tfim) then
      begin
        tper_fim := tfim;
        if (tper_ini > tfim) then
        begin
          next;
          continue;
        end;
      end;
      result := result + (DaysBetween(tper_fim, tper_ini) + 1);
      next;
    end;

  end;
  dmadofinan.qrFerias.Filtered := false;
end;

function Calcule_VlrFeriasnoPeriodoGozo(tinicio, tfim: TDateTime; tcod: string)
  : TAdoDataSet;
var
  tper_ini, tper_fim, ummesantes: TDateTime;
  mes_gozoini, mes_gozofim: TDateTime;
  dias_gozoini, dias_gozofim, diastotal: integer;
  fator, tvlrferias, fator2, tvlrferias2, sobra, totalfe: double;
begin
  result := TAdoDataSet.create(nil);
  with result.FieldDefs.AddFieldDef do
  begin
    Name := 'DATA';
    DataType := ftDate;
  end;
  With result.FieldDefs.AddFieldDef do
  begin
    name := 'COD';
    DataType := ftString;
    Size := 4;
  end;

  with result.FieldDefs.AddFieldDef do
  begin
    Name := 'GOZO_INI';
    DataType := ftDate;
  end;
  with result.FieldDefs.AddFieldDef do
  begin
    Name := 'GOZO_FIM';
    DataType := ftDate;
  end;
  with result.FieldDefs.AddFieldDef do
  begin
    Name := 'AQUIS_INI';
    DataType := ftDate;
  end;
  with result.FieldDefs.AddFieldDef do
  begin
    Name := 'AQUIS_FIM';
    DataType := ftDate;
  end;

  With result.FieldDefs.AddFieldDef do
  begin
    name := 'VLRFERIAS';
    DataType := ftBCD;
  end;
  With result.FieldDefs.AddFieldDef do
  begin
    name := 'VLR';
    DataType := ftBCD;
  end;
  With result.FieldDefs.AddFieldDef do
  begin
    name := 'TERCVLR';
    DataType := ftBCD;
  end;
  With result.FieldDefs.AddFieldDef do
  begin
    name := 'DIASGOZO';
    DataType := ftInteger;
  end;

  result.CreateDataSet;

  ummesantes := PrimeiroDiaMes(tinicio);
  dmadofinan.AtualQuery('FERIAS');
  dmadofinan.qrFerias.Filtered := false;
  dmadofinan.qrFerias.Filter := '(COD = ''' + tcod + ''') AND ' +
    ' (GOZO_INI >= #' + formatDateTime('dd/mm/yyyy',
    PrimeiroDiaMes(ummesantes - 1)) + '#) ' + ' AND (GOZO_INI <= #' +
    formatDateTime('dd/mm/yyyy', ultimodiames(tfim)) + '#) ';
  dmadofinan.qrFerias.Filtered := true;
  with dmadofinan.qrFerias do
  begin
    while not eof do
    begin
      tper_ini := FieldbyName('GOZO_INI').AsDateTime;
      tper_fim := FieldbyName('GOZO_FIM').AsDateTime;
      if (tper_ini < ummesantes) then
      begin
        tper_ini := tinicio;
        if (tper_fim < ummesantes) then
        begin
          next;
          continue;
        end;
      end;
      if (tper_fim > tfim) then
      begin
        tper_fim := tfim;
        if (tper_ini > tfim) then
        begin
          next;
          continue;
        end;
      end;
      if formatDateTime('yyyymm', FieldbyName('GOZO_INI').AsDateTime)
        = formatDateTime('yyyymm', FieldbyName('GOZO_FIM').AsDateTime) then
      begin
        result.Insert;
        result.FieldbyName('DATA').AsDateTime :=
          ultimodiames(FieldbyName('GOZO_INI').AsDateTime);
        result.FieldbyName('GOZO_INI').AsDateTime := FieldbyName('GOZO_INI')
          .AsDateTime;
        result.FieldbyName('GOZO_FIM').AsDateTime := FieldbyName('GOZO_FIM')
          .AsDateTime;
        result.FieldbyName('AQUIS_INI').AsDateTime := FieldbyName('AQUIS_INI')
          .AsDateTime;
        result.FieldbyName('AQUIS_FIM').AsDateTime := FieldbyName('AQUIS_FIM')
          .AsDateTime;
        result.FieldbyName('COD').asString := FieldbyName('COD').asString;
        result.FieldbyName('VLR').asFloat := FieldbyName('VLR').asFloat;
        result.FieldbyName('TERCVLR').asFloat := FieldbyName('TERCVLR').asFloat;
        result.FieldbyName('VLRFERIAS').asFloat := FieldbyName('VLR').asFloat +
          FieldbyName('TERCVLR').asFloat;
        result.FieldbyName('DIASGOZO').asInteger :=
          (DaysBetween(tper_fim, tper_ini) + 1);
        result.Post;
        next;
        continue; // o valor das ferias não precisa ser mexido
      end;
      // data do inicio do gozo_ está num mes e data do fim do gozo em outro mes
      // verifica se a data do inicio do gozo está dentro do periodo pesquisado
      dias_gozoini :=
        DaysBetween(ultimodiames(FieldbyName('GOZO_INI').AsDateTime),
        FieldbyName('GOZO_INI').AsDateTime) + 1;
      dias_gozofim := DaysBetween(FieldbyName('GOZO_FIM').AsDateTime,
        PrimeiroDiaMes(FieldbyName('GOZO_FIM').AsDateTime)) + 1;
      diastotal := DaysBetween(FieldbyName('GOZO_FIM').AsDateTime,
        FieldbyName('GOZO_INI').AsDateTime) + 1;
      fator := dias_gozoini / diastotal;

      fator2 := dias_gozofim / diastotal;

      totalfe := FieldbyName('VLR').asFloat + FieldbyName('TERCVLR').asFloat;

      tvlrferias := ptRound(fator * totalfe, 2);
      tvlrferias2 := ptRound(fator2 * totalfe, 2);
      sobra := totalfe - (tvlrferias + tvlrferias2);
      if (sobra <> 0.0) then
      begin
        if (fator >= fator2) then
        begin
          tvlrferias := tvlrferias + sobra;
          sobra := 0;
        end
        else
        begin
          tvlrferias2 := tvlrferias2 + sobra;
          sobra := 0;
        end;
      end;
      if (FieldbyName('GOZO_INI').AsDateTime >= tinicio) then
      // se está dentro do periodo pesquisado
      begin
        result.Insert;
        result.FieldbyName('DATA').AsDateTime :=
          ultimodiames(FieldbyName('GOZO_INI').AsDateTime);
        result.FieldbyName('GOZO_INI').AsDateTime := FieldbyName('GOZO_INI')
          .AsDateTime;
        result.FieldbyName('GOZO_FIM').AsDateTime := FieldbyName('GOZO_FIM')
          .AsDateTime;
        result.FieldbyName('AQUIS_INI').AsDateTime := FieldbyName('AQUIS_INI')
          .AsDateTime;
        result.FieldbyName('AQUIS_FIM').AsDateTime := FieldbyName('AQUIS_FIM')
          .AsDateTime;
        result.FieldbyName('COD').asString := FieldbyName('COD').asString;
        result.FieldbyName('VLR').asFloat := FieldbyName('VLR').asFloat;
        result.FieldbyName('TERCVLR').asFloat := FieldbyName('TERCVLR').asFloat;
        result.FieldbyName('VLRFERIAS').asFloat := tvlrferias;
        result.FieldbyName('DIASGOZO').asInteger := dias_gozoini;
        result.Post;

      end;
      if (FieldbyName('GOZO_FIM').AsDateTime <= tfim) then
      // se está dentro do periodo pesquisado
      begin
        result.Insert;
        result.FieldbyName('DATA').AsDateTime :=
          ultimodiames(FieldbyName('GOZO_FIM').AsDateTime);
        result.FieldbyName('GOZO_INI').AsDateTime := FieldbyName('GOZO_INI')
          .AsDateTime;
        result.FieldbyName('GOZO_FIM').AsDateTime := FieldbyName('GOZO_FIM')
          .AsDateTime;
        result.FieldbyName('AQUIS_INI').AsDateTime := FieldbyName('AQUIS_INI')
          .AsDateTime;
        result.FieldbyName('AQUIS_FIM').AsDateTime := FieldbyName('AQUIS_FIM')
          .AsDateTime;
        result.FieldbyName('COD').asString := FieldbyName('COD').asString;
        result.FieldbyName('VLR').asFloat := FieldbyName('VLR').asFloat;
        result.FieldbyName('TERCVLR').asFloat := FieldbyName('TERCVLR').asFloat;
        result.FieldbyName('VLRFERIAS').asFloat := tvlrferias2;
        result.FieldbyName('DIASGOZO').asInteger := dias_gozofim;
        result.Post;
      end;
      next;
    end;

  end;

end;

{
  function PegQuantidade(tquadra,tcodser,tnum:string;dtaponto,dtafim:tdate):double;
  var
  tunid, tcult : string;
  begin
  result := 0;
  if trim(tquadra) = '' then exit;
  if trim(tcodser) = '' then exit;
  tunid := ServicoUnid(tcodser);
  if trim(tnum) <> '' then  tcult := ModeloCultura(tnum);
  if (copy(tunid,1,2) = 'PL') and (trim(tcult) <> '') then
  result := PegPlantas(tquadra,tcult)
  else
  if (copy(tunid,1,3) = 'TAR')  then
  result := ptRound((2.333 * PegHectares(tquadra)),4)
  else
  if (copy(tunid,1,2) = 'CX')  then
  result := PegCaixas(tquadra,dtaponto,dtafim);
  end;
}

{ TDiaCodigo }

constructor TDiaCodigo.create;
begin
  Diarias := 0;
  Horas_Extra := 0;
  DiariasN := 0;
  Horas_ExtraN := 0;
  Horas_FEN := 0;
  Horas_FE := 0;
  Diarias_ADC := 0;
  GRATIF_ADC := 0;

end;

{ TobjSepareDOM_FER }

constructor TobjSepareDOM_FER.create;
begin
  vlr_dom := 0;
  horas_dom := 0;
  vlr_fer := 0;
  horas_fer := 0;

end;

end.
