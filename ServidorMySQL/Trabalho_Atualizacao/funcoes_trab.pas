unit funcoes_trab;

interface
uses
 Windows,  Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, AdoInt,AdoDb,DB, DBXJSON,funcoes_uti,classes_uti;//, funcoes,  DBFuncoes;



type

TObjPonto = class(TOBJECT)
  semana : TDate;
  inicio_semana : TDate;
  fim_semana : TDate;
  temDomingo : Boolean;
  IndDomingo : integer;
  Horas_Padrao : currency;
  NDias : integer;
  DiaInicial : integer;
  DiaFinal : integer;
end;



TCLTCodigo = Class(TObject)
  INDCod  : string;
  DESCCod  : string;
  Diarias   : Currency;
  Horas50   : Currency;
  Horas100  : Currency;
  HorasFe   : Currency;
  DiariasN  : double;
  Horas50N  : double;
  HorasFeN  : double;
  Diarias_ADC   : Currency;
  GRATIF_ADC   : Currency;
  Horas_Efetivas : Currency;
  Compati  : string;
  Quant : double;
end;

TDiaCodigo = Class(TObject)
  VetCod     : array of string;
  Diarias     : Currency;
  Horas_Extra : Currency;
  DiariasN     : Currency;
  Horas_ExtraN: Currency;

  Diarias_ADC     : Currency;
  GRATIF_ADC   : Currency;
end;

TCLTGleba = Class(TObject)
  Diarias   : double;
  // salario pago adcionalmente
  Diarias_ADC   : double;
  GRATIF_ADC   : double;
  Horas50   : double;
  Horas100  : double;
  HorasFe   : double;
  DiariasN  : double;
  Horas50N  : double;
  HorasFeN  : double;

  Horas_Efetivas : double;
  Quant : double;
  VlrDiaria : double;
  ok : string;
end;

TObjFI = class(TObject)
  FI : integer;
  Doenca : integer;
  FE : integer;
end;

TObjTrab = class(TObject)
  Vet3 : TList;
  Vet7 : TOBJFI;
  Vet2 : TStrings;
end;

TObjTarefa = class(TObject)
  Centros : TStrings;
//  Registros : TList;
end;

TObjRegistro = class(TObject)
  data : TDateTime;
  VALOR : double;
  FAZMOV : string;
  NUM_MOD : string;
  CODSER : string;
  BL : string;
  Tipo : string;
end;

TObjCentro = class(TObject)
    Registro : TObjRegistro;
    tot_valor : double;
    Hist   : string;
    tipo : string;
    tot_diarias : double;
    tot_diarias_ADC : double;
    tot_GRATIF_ADC : double;
    tot_horas : double;
    tot_quant :double;
    data : TDateTime;
end;

TObjVet3 = class(Tobject)
  Dados : TList;
  ponto : string;

end;

TObjGleba = class(Tobject)
  FAZMOV : string;
  BL : string;
  NUM_MOD : string;
  CODSER : string;
  Semana : TList;
//  CodGleba : TCLTGleba;
end;


TObjFerias = class(TObject)
   Ferias:Boolean;
   Salcontrib : double;
   INSS: double;
   SALFAM : double;
end;
//gratificação por atividade especial
TCLTGratif = Class(TObject)
  num_mod  : string;
  codser  : string;
  setor : string;
  perc_diaria : double;
  vlr_real : double;
  dta_ini : TDateTime;
  dta_fim : TDateTime;
end;



TAtualizaFolha = class(TComponent)

  oModelo : TClassModelo;
  oservico : TClassServico;
  ListaTRab : TStrings;
  ListaTarefa : TStrings;
  Campo_Mov : TList;

  private
    dircampotrabalho:string;
    direscritorestoque:string;
    adocltfolhageral :TAdoDataSet;
    adoTabSal : TAdoDataSet;
    adoTabInss : TAdoDataSet;
    adoTabSalFam : TAdoDataSet;
    adoTabIRDedu : TAdoDataSet;
    adoTabIR : TAdoDataSet;
     IndTrab, IndTarefa : integer;
  FolhaPack : boolean;
  public
   Tipo : string;
   TABCODIGo : TStringList;
   TABGratif : TStringList;
   diretoriobase : string;
   inicio,fim ,DataDigitada : TDateTime;
   Perc_Adiant : double;
   SalMin,fgts : double;
    constructor Create(AOwner: TComponent);override;
    destructor Destroy; override;
   function Gera_Arquivo(tdata:TdateTime):TJSONArray;
   function CodificaDatas(tdata:TdateTime):boolean;
   function Gera_Tarefa:boolean;
   function Gera_Valores:boolean;
   function Atualiza_Tarefa:Boolean;
   function Atualiza_Folha:Boolean;
   function Atualiza_Adiant:Boolean;
   function Enche_TabCodigo:TStringList;
   function Enche_TabGratif:TStringList;

   function ValoresFerias(ttrab:string;fim:TdateTime):TobjFerias;
   function Valor_FGts(salario:double;tdata:TDateTime):double;
   function Vlr_SalMensal(diariaGlobal,tsal:double):TCLTGleba;
   function EsteMEsHoras:TCLTGleba;
   function Domingo_HExtra(thoras,tsal:double):double;
   function Normal_HExtra(thoras,tsal:double):double;
   function Noturno_HExtra(thoras,tsal:double):double;


   function EstaSemanaHoras(n:integer):TCLTGleba;

   function Em_Ferias(tcod:string;tdata:TDateTime):Boolean;
   function Grave_Real_Corrente(SalMes,horasMes:TCltGleba;tcentro,tponto:string;tsal,dia_real:double;ndias_periodo,dias_trab:integer):TList;
   function Preencha_Emp(oRegistro:TObjRegistro;oCentro:TObjCentro):string;
   function COmpacteCLTFolha:boolean;
   function Peg_Ponto(tdata : TDateTime):TList;
   function Peg_Ponto_LongoPeriodo(tdata,tdata2 : TDateTime):TList;

   function TesteAdiantamento(inicio,fim:Tdate):boolean;

   function Descubra_Salbase(tcod:string;tsalbase:double;tUlt_Atual,tdata2:TDateTime):double;
   function Valor_SalMin(tdata:TDateTime) : double;
   function Valor_TaxaFgts(tdata:TDateTime) : double;
   function PegQuantidade(tquadra,tcodser,tnum:string;dtaponto,dtafim:tdate):double;
   function Pesquise_Dep(tcod:string;tdata:TDateTime):integer;
   function Pesquise_IRDep(tcod:string;tdata:TDateTime):integer;
   function PesqDeduzIR(tcod:string;tdata:TDateTime):double;
   function Valor_DeduzIR(tdata:TDateTime) : double;
   function CalcSalbase(tcod:string;tsalbase:double;tadmi,tdata:TDateTime):double;
   function TaxaInss(tdata:TDateTime;tvalor:double):double;
function Calc_SalFAm(tdata:TDateTime;tvalor:double;depend:integer):double;
function CalcInss(tdata:TDateTime;tvalor:double):double;

function CalcIRF(tcod:string;tdata:TDateTime;tvalor,tinss:double):double;

end;






{function Pesquise_IRDep(tcod:string;tdata:TDateTime):integer;
function PesqDeduzIR(tcod:string;tdata:TDateTime):double;
function Valor_DeduzIR(tdata:TDateTime) : double;
 }



//function Valor_SalMin(tdata:TDateTime) : double;
function DiadoPonto(tdata:TdateTime;tconst : string):Tdate;
function DiaFinaldoPonto(tdata:TdateTime;tconst : string):Tdate;
function DiadaSemana(tdata:TdateTime):string;

//function CalcSalbase(tcod:string;tsalbase:double;tadmi,tdata:TDateTime):double;
//function MudeFormato_DOS_Windows:Boolean;
//function PegQuantidade(tquadra,tcodser,tnum:string;dtaponto,dtafim:tdate):double;


function PegValorDiariaAvulso(ttrab:string;tdata:TDateTime):double;
//function CompacteCLTADIANT:boolean;
//function CompacteCLTFOLHA:boolean;

function VerifiqueAnosIndez(admi,opcao:tdatetime):integer;

function FaltasInJustificadas(inicio,fim:TDateTime;ttrab:string):integer;
function PegCodigoPOnto(i_Inicio,i_fim:integer;tponto,tcodigo:string):integer;
function DireitoFerias_Faltas(nfaltas:integer):integer;

function DtaPagQuinzena(tdata:TdateTime):TdateTime;





const
{$IFDEF MLSA}
   _DIADASEMANA = 'Quinta';
   _DIAFIMDASEMANA = 'Quarta';


{$ELSE}

   {$IFDEF RENATO}
      _DIADASEMANA = 'Quinta';
      _DIAFIMDASEMANA = 'Quarta';
   {$ELSE}
       _DIADASEMANA = 'Quarta';
       _DIAFIMDASEMANA = 'Terça';

   {$ENDIF}


{$ENDIF}


implementation


function TAtualizaFolha.Descubra_Salbase(tcod:string;tsalbase:double;tUlt_Atual,tdata2:TDateTime):double;
var
adodataset : TAdoDataSet;
str :string;
begin
 result := tsalbase;
 if result = 0 then
    result := 1;

 str := 'SELECT TRAB,DATA,REAJ FROM CLTREAJ WHERE (TRAB = '''+tcod+''')';
 adodataset := AdoQuery(dircampotrabalho,str,'IREJ2');
 with adodataset do
 begin
   if Active = false then  Active := true;
   First;
   while not eof do begin

    if (formatDateTime('yyyymm',tult_atual) < formatDateTime('yyyymm',tdata2)) then
    begin
      while not eof and   (FieldbyName('TRAB').AsString = tcod) and
          (formatDateTime('yyyymm',tdata2) >= formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime)) do
      begin
         if not FieldbyName('REAJ').isnull then
            result := ptRound( result * ( 1+ (FieldbyName('REAJ').asFloat/100) ) ,4) ;
         next;
      end;
     end
     else
     begin
       while not eof and   (FieldbyName('TRAB').AsString = tcod) and
           (formatDateTime('yyyymm',tdata2) >= formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime)) do
         next;
       while not eof and   (FieldbyName('TRAB').AsString = tcod) and
           (formatDateTime('yyyymm',tult_Atual) >= formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime)) do
       begin
          if not FieldbyName('REAJ').isnull then
            result := ptRound(result * (1+(FieldbyName('REAJ').asFloat/100) ),4) ;
          next;
      end;
    end;
   end;
end;

end;


// duplicado com calcSalmin
function TAtualizaFolha.Valor_TaxaFGts(tdata: TDateTime): double;
begin
 result := 0;


with adotabsal  do
begin
 if Active = false then  Active := true;
 first;
 while not eof and ( formatDateTime('yyyymm',FieldByName('DATA').asDateTime) > formatDateTime('yyyymm',tdata) ) do
    next;
 if eof then
    ShowMessage('Informe FGTS')
 else
    result := FieldbyName('FGTS').asFloat;
end;
 if (result <> 0) and (formatDateTime('yyyymm',tdata) > '200203') then
  begin
    result := ptTruncRound(result,2);
  end;


end;

function TAtualizaFolha.Valor_SalMin(tdata:TDateTime) : double;
begin
 result := 0;
with adotabsal  do
begin
 if Active = false then  Active := true;
 first;
 while not eof and ( formatDateTime('yyyymm',FieldByName('DATA').asDateTime) > formatDateTime('yyyymm',tdata) ) do
    next;

 if eof then
    ShowMessage('Informe Sal Minimo')
 else
    result := FieldbyName('VALOR').asFloat;
end;

end;

function DiadoPonto(tdata:TdateTime;tconst : string):Tdate;

begin
result := tdata;
while (UpperCase(DiadaSemana(result)) <> UpperCase(tconst)) do  //Wednesday"
   result := result - 1;
end;

function DiaFinaldoPonto(tdata:TdateTime;tconst : string):Tdate;
begin
result := tdata;
while (UpperCase(DiadaSemana(result)) <> UpperCase(tconst)) do  //Wednesday"
   result := result - 1;
end;



function DiadaSemana(tdata:TdateTime):string;
var
Dias : array[1..7] of string;
begin
result := '';
if tdata = 0 then exit;
Dias[1] := 'Domingo';
Dias[2] := 'Segunda';
Dias[3] := 'Terca';
Dias[4] := 'Quarta';
Dias[5] := 'Quinta';
Dias[6] := 'Sexta';
Dias[7] := 'Sabado';
result := Dias[(DayofWeek(tdata))]
end;


function TAtualizaFolha.Peg_Ponto(tdata : TDateTime):TList;
var
ano,mes,dia : word;
inicio , fim  : TDateTime;
objPonto : TObjPOnto;
i, ind_semana , j: integer;
temsabado : boolean;
begin
result := TList.Create;
DecodeDate(tdata,ano,mes,dia);
inicio := ENCodeDate(ano,mes,1);
if tipo = '' then
   fim := UltimoDiaMes(tdata)
else if tipo = 'W' then  //
   fim := DiadoPonto(dataDigitada,_DIADASEMANA)
else
   fim := DiaFinaldoPonto(dataDigitada,_DIAFIMDASEMANA);

tdata := DiadoPonto(tdata,_DIADASEMANA);


while (tdata <= fim) do
begin
   objPOnto := TObjPOnto.Create;
   with objPOnto do
   begin
      semana := tdata;
      temDomingo := false;
      IndDomingo := 0;
      inicio_semana := tdata;
      Horas_Padrao := 44;
      NDias := 0;
      fim_semana := inicio_semana + 6;
      ind_semana := 1;
      if inicio > inicio_semana then inicio_semana := inicio;
      if fim < fim_semana then
        fim_semana := fim;
      Ndias := round(fim_semana - inicio_semana) + 1 ;
      DiaInicial := (7 - NDias) + 1;
      if ((fim_semana = fim) and (NDias <> 7)) then DiaInicial := 1;
      DiaFinal := DiaInicial + NDias - 1;
      temsabado := false;
      while ((inicio_semana+ indDomingo) <= fim_semana) and (not TemDomingo) do
      begin
          if DiadaSemana(inicio_semana + indDomingo) = 'Sabado' then
          begin
             temsabado := true;

          end;
          if DiadaSemana(inicio_semana + indDomingo) = 'Domingo' then
          begin
             temDomingo := true;
             break;
          end;
          INC(IndDomingo,1);
      end;
      if (inicio_Semana < strtodate('29/02/2012')) then
      begin
        if (not TemDomingo) then  IndDomingo := 0
        else
           IndDomingo := DiaInicial + IndDomingo;
      end
      else
      begin
       if (not TemDomingo) then
       begin
           IndDomingo := 0;
           if (temsabado) then
               IndDomingo := DiaInicial + IndDomingo;
       end
       else
           IndDomingo := DiaInicial + IndDomingo;
         end;

   //   if (not TemDomingo) then  IndDomingo := 0
    //  else
      //   IndDomingo := DiaInicial + IndDomingo;
   end;
   result.Add(objPonto);
   tdata := tdata + 7;
end;

for i := 0 to result.Count - 1 do
begin
   objPonto := Result[i];
   with ObjPonto do
   begin
     if (( (i = (result.Count - 1)) or (i = 0) ) and TemDomingo) then
     begin
       j := 0;
       horas_padrao := 0;
       while (inicio_semana+j) <= fim_semana do
       begin
          if DiaDaSemana(inicio_semana + j) <> 'Domingo' then
             if DiaDaSemana(inicio_semana + j) = 'Sabado' then
                horas_padrao := Horas_padrao + 4
             else
                 horas_padrao := Horas_padrao + 8;
          INC(j,1);
       end;
     end;
   end;
end;
end;

function TAtualizaFolha.Peg_Ponto_LongoPeriodo(tdata,tdata2 : TDateTime):TList;
var
ano,mes,dia : word;
inicio , fim  : TDate;
objPonto : TObjPOnto;
i, ind_semana , j: integer;
begin
result := TList.Create;
//DecodeDate(tdata,ano,mes,dia);
inicio := tdata; //  ENCodeDate(ano,mes,1);

fim := DiaFinaldoPonto(tdata2,_DIAFIMDASEMANA);

tdata := DiadoPonto(tdata,_DIADASEMANA);


while (tdata <= fim) do
begin
   objPOnto := TObjPOnto.Create;
   with objPOnto do
   begin
      semana := tdata;
      temDomingo := false;
      IndDomingo := 0;
      inicio_semana := tdata;
      Horas_Padrao := 44;
      NDias := 0;
      fim_semana := inicio_semana + 6;
      ind_semana := 1;
      if inicio > inicio_semana then inicio_semana := inicio;
      if fim < fim_semana then
        fim_semana := fim;
      Ndias := round(fim_semana - inicio_semana) + 1 ;
      DiaInicial := (7 - NDias) + 1;
      if ((fim_semana = fim) and (NDias <> 7)) then DiaInicial := 1;
      DiaFinal := DiaInicial + NDias - 1;
      while ((inicio_semana+ indDomingo) <= fim_semana) and (not TemDomingo) do
      begin
          if DiadaSemana(inicio_semana + indDomingo) = 'Domingo' then
          begin
             temDomingo := true;
             break;
          end;
          INC(IndDomingo,1);
      end;
      if (inicio_Semana < strtodate('29/02/2012')) then
      begin
        if (not TemDomingo) then  IndDomingo := 0
        else
           IndDomingo := DiaInicial + IndDomingo;
      end
      else
      begin
        if (not TemDomingo) then  IndDomingo := -1
         else
         IndDomingo := DiaInicial + IndDomingo;
      end;

   end;
   result.Add(objPonto);
   tdata := tdata + 7;
end;

for i := 0 to result.Count - 1 do
begin
   objPonto := Result[i];
   with ObjPonto do
   begin
     if (( (i = (result.Count - 1)) or (i = 0) ) and TemDomingo) then
     begin
       j := 0;
       horas_padrao := 0;
       while (inicio_semana+j) <= fim_semana do
       begin
          if DiaDaSemana(inicio_semana + j) <> 'Domingo' then
             if DiaDaSemana(inicio_semana + j) = 'Sabado' then
                horas_padrao := Horas_padrao + 4
             else
                 horas_padrao := Horas_padrao + 8;
          INC(j,1);
       end;
     end;
   end;
end;
end;






function TAtualizaFolha.Enche_TabCodigo:TstringList;
var
oCodigo : TCLTCodigo;
adodataset : TAdoDataSet;
str :string;
begin
 str := 'SELECT * FROM CLTCODIG';
 adodataset := AdoQuery(dircampotrabalho,str,'');
result := TStringList.Create;
result.Clear;
with adodataset do
begin
  active := true;
  first;
  while not eof do
  begin
    if FieldByName('INDCOD').isnull then
    begin
       next;
       continue;
    end;
    oCodigo := TCLTCodigo.Create;
    oCodigo.DescCod := FieldByName('DESCCOD').asString;
    oCodigo.INDCod := FieldByName('INDCOD').asString;
    oCodigo.Diarias   := FieldByName('FATOR').asCurrency; // 3  horas normais
    oCodigo.Horas_Efetivas   := FieldByName('HORAS').asCurrency; // 4 horas efetivas
    oCodigo.Horas50   := FieldByName('X_HORAS').asCurrency; // 5 horas 50
    oCodigo.Horas100   := FieldByName('NOTURNO').asCurrency; // 6  horas 100
    oCodigo.Compati := FieldByName('COMPATI').asString;  // 7
    oCodigo.HorasFe   := FieldByName('H_NORMAL').asCurrency; // 8 horas Feriado
    //entrar com salario adcional

    result.AddObject(FieldByName('INDCOD').asString,oCodigo);
    next;
  end;
  active := false;
end;


end;

function TAtualizaFolha.Enche_TabGratif:TstringList;
var
oCodigo : TCLTGratif;
adodataset : TAdoDataSet;
tsetor,str : string;
begin
result := TStringList.Create;
result.Clear;

 str := 'SELECT * FROM GRATIF WHERE '+
    '(DTA_INI <= CTOD('''+Formatdatetime('mm/dd/yyyy',inicio) +''') ) '+
    '( (DTA_FIM > CTOD('''+Formatdatetime('mm/dd/yyyy',fim) +''') ) or  '+
     '( DTA_FIM is null ) ) ';
 adodataset := AdoQuery(dircampotrabalho,str,'');


try
with adodataset do
begin
 active := true;
 first;
 while not eof do
 begin
    if FieldByName('CODSER').isnull then
    begin
       next;
       continue;
    end;
    if FieldByName('PERCENT').isnull then
    begin
       next;
       continue;
    end;
    if FieldByName('VLRDIARIA').isnull then
    begin
       next;
       continue;
    end;
    oCodigo := TCLTGRATIF.Create;
    oCodigo.num_mod := FieldByName('NUM_MOD').asString;
    oCodigo.codser := FieldByName('CODSER').asString;
    oCodigo.setor   := FieldByName('SETOR').asString;
    oCodigo.perc_diaria   := FieldByName('PERCENT').asCurrency; // 4 horas efetivas
    oCodigo.vlr_real   := FieldByName('VLRDIARIA').asCurrency; // 5 horas 50
    oCodigo.Dta_INI  :=  FieldByName('DTA_INI').asDateTime;
    oCodigo.Dta_FIM  :=  FieldByName('DTA_FIM').asDateTime;
    tsetor :=  FieldByName('SETOR').asString;
    if tsetor = '' then
       tsetor := '  ';
    result.AddObject(tsetor+FieldByName('CODSER').asString,oCodigo);
   next;
 end;
 active := false;
 destroy;
end;
except
  raise;
end;

end;



constructor TAtualizaFolha.Create(AOwner: TComponent);
begin
  inherited Create(Aowner);
  Tipo := '';
  salmin := 0;
  fgts := 0;
  TabCodigo := nil;
  tabGratif := nil;
  ListaTRab := TStringList.Create;
  ListaTarefa := TStringList.Create;
  indtrab := -1;
  indtarefa := -1;
  campo_mov := nil;
  Perc_Adiant := 40;  // percentual do adiantamento
  oModelo := TClassModelo.Create(nil);
  oservico := TClassServico.Create(nil);
  adocltfolhageral := TAdoDataSet.Create(nil);
end;

destructor TAtualizaFolha.Destroy;
begin
  if TabCodigo <> nil then
     TabCodigo.Destroy;
  if TabGratif <> nil then
     TabGratif.Destroy;

  if Campo_mov <> nil then
     Campo_Mov.Destroy;
  ListaTRab.Destroy;
  ListaTaRefa.Destroy;
  oModelo.Destroy;
  oservico.Destroy;
  adocltfolhageral.Destroy;
  inherited;
end;



function TAtualizaFolha.Gera_Arquivo(tdata : TDateTime):TJSONArray;
var
ListaCodigo : TStrings;
//arraycodigos : TJsonArray;
begin

result := TJSonArray.Create;
//arraycodigos := TJsonArray.Create;

direscritorestoque := diretoriobase+'\ESCRITOR';
dircampotrabalho   :=diretoriobase+'\TRABALHO';

omodelo.Execute(dircampotrabalho);
oservico.Execute(dircampotrabalho);


adoTabSal := AdoQuery(dircampotrabalho,
  'SELECT  data, valor, fgts FROM TABSAL WHERE (valor <> 0) ORDER BY DATA DESC');
adoTabInss := AdoQuery(dircampotrabalho,
    'SELECT data, faixa, valor1, valor2, taxa FROM TABINSS  ORDER BY DATA DESC,faixa ');
adoTabIR := AdoQuery(dircampotrabalho,
            'SELECT  data, faixa, base1, base2, aliq, deduzir FROM TABIR  ORDER BY DATA DESC,faixa');
adoTabIRDedu := AdoQuery(dircampotrabalho,
            'SELECT data, deducao FROM IRDEDU ORDER BY DATA DESC');
adoTabSalFam := AdoQuery(dircampotrabalho,
            'SELECT data, faixa, valor1, valor2, salfam FROM SALFAM ORDER BY DATA DESC,faixa');




CodificaDatas(tdata);
if tipo = 'A'  then // adiantamento
  if not TesteAdiantamento(inicio,fim) then exit;

salmin := Valor_SalMin(fim);
fgts :=  Valor_TaxaFgts(fim);

folhaPack := false;
Campo_Mov := Peg_Ponto(inicio);

TabCodigo := Enche_TabCodigo;
TabGratif  := Enche_tabGratif;


//FolhaPack := false;

Gera_Tarefa;

Atualiza_Tarefa;
Gera_Valores;

if tipo = '' then
   Atualiza_Folha
else
  if tipo = 'A'  then // adiantamento
    Atualiza_Adiant;

adoTabSal.Destroy;
adoTabInss.Destroy;
adoTabIR.Destroy;
adoTabIRDedu.Destroy;
adoTabSalFam.Destroy;

//  if folhaPack then
 //    CompacteCLTFOlha;

 result.AddElement(TJSonTrue.Create);
// result.AddElement(arraycodigos);

end;


    { TODO : Verificar a quest~~ao do falseo ponto para MLSA }
function TAtualizaFolha.Gera_Valores:Boolean;
const
  _TIPOMOV = 'D';
var
  i,  j,z ,ind_gleba, ind_tab,w , n: integer;
  BMark  : TBookMark;
  tindexName : string;
  tactive  : boolean;
  oTrab : TObjTRab;
  oVet3 : TObjVet3;
  oGleba : TobjGleba;
  desconta_remun : boolean;
  ovet_b11 : TCLTCodigo;
  oPonto : TObjPonto;
  oCodigo : TCLTCodigo;
  campo : string;
  vet_Sabado : TStrings;
  DiaCodigo : TDiaCodigo;
  tret : boolean;
  CodGleba : TCLTGLeba;
   indgratif : integer;
  oGratifica : TCLTGRATIF;
  adocltponto : TAdoDataset;
  str : string;
begin

 ListaTRab.Clear;

 vet_Sabado := TStringList.Create;
 for i := 1 to 4 do
    vet_sabado.add(' '+inttostr(i));
 for i := 1 to 9 do
    vet_sabado.add('.'+inttostr(i));

  oGratifica := nil;

   for i := 0 to Campo_mov.Count - 1 do
   begin
      oPonto := TObjPonto(Campo_Mov[i]);

      str := 'SELECT * FROM CLTPONTO WHERE '+
      ' DATA = CTOD('''+Formatdatetime('mm/dd/yyyy',TObjPonto(Campo_mov[i]).semana) +''' ) ';
      adocltponto := AdoQuery(dircampotrabalho,str,'IP2');

      oTRab := nil;
      with adocltponto do begin
        while not eof and (FieldbyName('DATA').asDateTime = TObjPonto(Campo_mov[i]).semana) do
        begin
         if FieldbyName('TIPOMOV').asString  <> _TIPOMOV then
         begin
            next;
            oTRab := nil;
            continue;
          end;
          if (tipo = 'A')  and  false then //        EmFerias(FieldbyName('TRAB').asString,fim) then
          begin
            next;
            oTRab := nil;
            continue;
          end;

          indTrab := ListaTRab.IndexOf(FieldbyName('TRAB').asString);
          if indTrab = -1 then
          begin
             oTrab := TObjTRab.Create;
             with otrab do
            begin
             vet2 := TStringList.Create;
             vet7 := TObjFi.Create;
             Vet3    := TList.Create;
             Vet7.FI := 0;
             Vet7.FE := 0;
             Vet7.Doenca := 0;
           end;
           for j := 0 to Campo_mov.Count - 1 do
           begin
             oVet3 := TobjVet3.Create;
             oVet3.ponto := '';
             oVet3.Dados := TList.Create;
             for z := 0 to (7-1) do //  TObjPonto(Campo_Mov[j]).Ndias do // ?? indexacao do dia sera a partir de zero?
             begin
                  DiaCodigo := TDiaCodigo.Create;
                  with DiaCodigo do
                  begin
                     SetLength(vetCod,1);
                     vetCod[0] := '  ';
                     Diarias := 0;
                     Horas_extra := 0;
                     Diarias_ADC := 0;
                     GRATIF_ADC := 0;
                  end;
                  oVet3.Dados.Add(DiaCodigo);
              end;
              oTrab.Vet3.Add(oVet3);

           end;
           ListaTRab.AddObject(FieldbyName('TRAB').asString,oTrab);
           indtrab := ListaTRab.IndexOf(FieldbyName('TRAB').asString);
        end
        else
          oTrab := TObjTrab(ListaTRab.Objects[indtrab]);




        Desconta_remun := true;
        oVet3  := oTRab.Vet3[i];

        while (not eof) and (FieldbyName('TRAB').asString =
                 ListaTRab.Strings[indTRab])
         and (FieldbyName('DATA').asDateTime = TObjPonto(Campo_mov[i]).semana) do
        begin

          if FieldbyName('TIPOMOV').asString  <> _TIPOMOV then
          begin
            next;
            continue;
          end;
          if FieldbyName('TIPOMOV').asString = 'D' then
          begin
             if (FieldByName('FAZMOV').isnull and
                 FieldbyName('BL').isNull  and  FieldbyName('NUM_MOD').isNull
                 and FieldbyName('CODSER').isNull and
                 FieldbyName('DIA1').isNull and FieldbyName('DIA2').isNull and
                 FieldbyName('DIA3').isNull and FieldbyName('DIA4').isNull and
                 FieldbyName('DIA5').isNull and FieldbyName('DIA6').isNull and FieldbyName('DIA6').isNull) then
             begin
                next;
                continue;
             end;

             ind_gleba := oTRab.Vet2.IndexOf(FieldByName('FAZMOV').asString +
               FieldbyName('BL').asString + FieldbyName('NUM_MOD').asString +
               FieldbyName('CODSER').asString);



             if (ind_Gleba = - 1) then
             begin
                 oGleba := TobjGleba.Create;
                 oGleba.FAZMOV := FieldByName('FAZMOV').asString;
                 oGleba.BL := FieldByName('BL').asString;
                 oGleba.NUM_MOD := FieldByName('NUM_MOD').asString;
                 oGleba.CODSER := FieldByName('CODSER').asString;
                 oGleba.Semana := TList.Create;

                 for j := 0 to Campo_mov.Count - 1 do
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
                      vlrdiaria := 0;
                      quant := 0;
                      ok := '';
                    end;
                    oGLeba.Semana.Add(CodGLeba);
                 end;
                 oTRab.Vet2.AddObject(FieldByName('FAZMOV').asString +
                   FieldbyName('BL').asString + FieldbyName('NUM_MOD').asString +
                   FieldbyName('CODSER').asString,oGleba);

                 ind_gleba := oTRab.Vet2.IndexOf(FieldByName('FAZMOV').asString +
                    FieldbyName('BL').asString + FieldbyName('NUM_MOD').asString +
                    FieldbyName('CODSER').asString);
             end
             else
                 oGleba := TObjGleba(oTRab.Vet2.Objects[ind_Gleba]);



             CodGleba := oGleba.Semana[i];

             if not FieldbyName('QUANT').isNull then
                CodGLeba.Quant := CodGLeba.Quant  + FieldbyName('QUANT').asFloat;
             if not FieldbyName('OK').isNull then
             begin // alterei aqui em junho de 2011
                if FieldbyName('QUANT').isNull then
                   CodGLeba.Quant := CodGLeba.Quant  +
                     PegQuantidade(FieldbyName('BL').asString,FieldbyName('CODSER').asString,FieldbyName('NUM_MOD').asString,oponto.semana,oponto.semana);
               codgleba.ok := 'X';
             end;
                                   //+ FieldbyName('NUM_MOD').asString
             indgratif := TabGratif.IndexOf(FieldbyName('SETOR').asString + FieldbyName('CODSER').asString);
             if (indgratif = -1) then
                indgratif := TabGratif.IndexOf('  '  + FieldbyName('CODSER').asString);
             if (indgratif <> -1) then
             begin
                 oGratifica := TCLTGratif(TabGratif.Objects[indgratif]);
                 if ((ogratifica.perc_diaria = 0) and (ogratifica.vlr_real > 0) and (FieldbyName('QUANT').asFloat > 0) ) then
                   begin
                      CodGLeba.GRATIF_ADC := CodGLeba.GRATIF_ADC   + ( FieldbyName('QUANT').asFloat * ogratifica.vlr_real );
                      DiaCodigo := ovet3.Dados[oPOnto.DiaInicial-1];
                      DiaCodigo.GRATIF_ADC := DiaCodigo.GRATIF_ADC + ( FieldbyName('QUANT').asFloat * ogratifica.vlr_real );
                      ovet3.Dados[oPOnto.DiaInicial-1] := DiaCodigo;
                   end;
             end;
             if  (ListaTRab[indtrab] = '8474') then
                 indgratif := -1;
             for j := oPOnto.DiaInicial to oPonto.DiaFinal  do
             begin
                campo := 'DIA'+trim(inttostr(j));
                if fieldbyName(campo).isnull then continue;
                ind_tab := TabCodigo.IndexOf(fieldbyName(campo).asString);
                if ind_tab = -1 then
                begin
                   ShowMessage('Tabela de Codigo Incoerente :'+fieldbyName(campo).asString);
                   continue;
                end;
                oCodigo := TCLTCodigo(TabCodigo.Objects[ind_tab]);

                DiaCodigo := ovet3.Dados[j-1];
                if (oCodigo.Horas50 = 0) and (oCodigo.Horas100 = 0) THEN
                with DiaCodigo do
                begin
                   tret := false;
                   for z := Low(VetCod) to High(VetCod) do
                   begin
                     if VetCod[z] = '  ' then
                     begin
                        VetCod[z] := oCodigo.INDCOD;
                        tret := true;
                        break;
                     end;
                   end;
                   if tret = false then
                   begin
                      SetLength(VetCod,High(VetCod)+2);
                      VetCod[High(VetCod)] := oCodigo.INDCOD;
                   end;
                end;

                if ocodigo.indcod = 'FI' then
                begin
                   oTrab.Vet7.FI := oTrab.Vet7.FI + 1;
                   desconta_remun := true;

                end;
                if ocodigo.indcod = 'A' then
                begin

                   oTrab.Vet7.Doenca := oTrab.Vet7.Doenca + 1;

                end;
                if ocodigo.indcod = 'FE' then
                begin
                   oTrab.Vet7.FE := oTrab.Vet7.FE + 1;
                   if (oPonto.temDomingo) and (j = oPonto.IndDomingo) then
                      desconta_remun := true;

                end;

              // horario normal

                if oCodigo.Diarias > 0 then
                begin

                   if (fim < strtodate('01/01/2012')) then
                   begin

                     if (oPonto.IndDomingo = j) and (ocodigo.Horas_Efetivas > 0) then
                     begin
                       CodGLeba.HorasFe := CodGLeba.HorasFe + oCodigo.Diarias;
                       DiaCodigo.Horas_extra := DiaCodigo.Horas_extra + oCodigo.Diarias;
                       if (FieldbyName('NOTURNO').AsString = 'X') then
                       begin
                           CodGLeba.HorasFeN := CodGLeba.HorasFeN + oCodigo.Diarias;
                           DiaCodigo.Horas_extraN := DiaCodigo.Horas_extraN + oCodigo.Diarias;
                       end;
                     end
                     else       // caso de sabado
                        if ((oPonto.IndDomingo -1 ) = j) and (Vet_Sabado.IndexOf(ocodigo.indcod) <> -1) then
                        begin
                           CodGLeba.Diarias := CodGLeba.Diarias + ( oCodigo.Diarias * 2);
                           DiaCodigo.Diarias := DiaCodigo.Diarias + ( oCodigo.Diarias * 2);
                           if (FieldbyName('NOTURNO').AsString = 'X') then
                           begin
                              CodGLeba.DiariasN := CodGLeba.DiariasN + ( oCodigo.Diarias * 2);
                              DiaCodigo.DiariasN := DiaCodigo.DiariasN + ( oCodigo.Diarias * 2);

                            end;
                        end
                        else
                        begin
                          CodGLeba.Diarias := CodGLeba.Diarias + oCodigo.Diarias;
                          DiaCodigo.Diarias := DiaCodigo.Diarias + oCodigo.Diarias ;
                          if (FieldbyName('NOTURNO').AsString = 'X') then
                          begin
                             CodGLeba.DiariasN := CodGLeba.DiariasN + oCodigo.Diarias;
                             DiaCodigo.DiariasN := DiaCodigo.DiariasN + oCodigo.Diarias ;
                           end;
                        end;
                   end
                   else
                   begin



                      if ((oPonto.IndDomingo -1 ) = j) and (Vet_Sabado.IndexOf(ocodigo.indcod) <> -1) then
                      begin
                         CodGLeba.Diarias := CodGLeba.Diarias + ( oCodigo.Diarias * 2);
                         DiaCodigo.Diarias := DiaCodigo.Diarias + ( oCodigo.Diarias * 2);
                         if (FieldbyName('NOTURNO').AsString = 'X') then
                         begin
                            CodGLeba.DiariasN := CodGLeba.DiariasN + ( oCodigo.Diarias * 2);
                            DiaCodigo.DiariasN := DiaCodigo.DiariasN + ( oCodigo.Diarias * 2);

                         end;
                      end
                      else
                      begin
                        CodGLeba.Diarias := CodGLeba.Diarias + oCodigo.Diarias;
                        DiaCodigo.Diarias := DiaCodigo.Diarias + oCodigo.Diarias ;
                        if (FieldbyName('NOTURNO').AsString = 'X') then
                        begin
                           CodGLeba.DiariasN := CodGLeba.DiariasN + oCodigo.Diarias;
                           DiaCodigo.DiariasN := DiaCodigo.DiariasN + oCodigo.Diarias ;
                        end;
                      end;
                   end;
                end;
                if oCodigo.HorasFe > 0 then
                begin
                   CodGLeba.HorasFe := CodGLeba.HorasFe + oCodigo.HorasFe;
                   DiaCodigo.Horas_Extra := DiaCodigo.Horas_Extra + oCodigo.HorasFe;
                   if (FieldbyName('NOTURNO').AsString = 'X') then
                   begin
                      CodGLeba.HorasFeN := CodGLeba.HorasFeN + oCodigo.HorasFe;
                      DiaCodigo.Horas_ExtraN := DiaCodigo.Horas_ExtraN + oCodigo.HorasFe;

                   end;
                end;

                if oCodigo.Horas50 > 0 then
                begin
                    CodGLeba.Horas50 := CodGLeba.Horas50 + oCodigo.Horas50;
                    if (FieldbyName('NOTURNO').AsString = 'X') then
                    begin
                       CodGLeba.Horas50N := CodGLeba.Horas50N + oCodigo.Horas50;
                    end;
                 //    DiaCodigo.Horas_Extra := DiaCodigo.Horas_Extra + oCodigo.Horas50;
                end;
                if (fim < strtodate('01/01/2012')) then
                begin

                  if oCodigo.Horas100 > 0 then
                   begin
                     CodGLeba.Horas100 := CodGLeba.Horas100 + oCodigo.Horas100;

                     //DiaCodigo.Horas_extra := DiaCodigo.Horas_Extra + oCodigo.Horas100;
                   end;
                end;
                   // HORAS EFETIVAMENTE TRABALHADAS

                if oCodigo.Horas_Efetivas > 0 then
                begin
                     if ((oPonto.IndDomingo -1 ) = j) and (ocodigo.indcod = 'X') then
                     begin
                        CodGLeba.Horas_Efetivas := CodGLeba.Horas_Efetivas + (oCodigo.Horas_Efetivas/2);
                        if (indgratif > -1) then
                        begin
                          CodGLeba.Diarias_ADC := CodGLeba.Diarias_ADC   + ( (oCodigo.Horas_Efetivas/2) * (ogratifica.perc_diaria/100));
                          DiaCodigo.Diarias_ADC := DiaCodigo.Diarias_ADC + ( (oCodigo.Horas_Efetivas/2) *  (ogratifica.perc_diaria/100));
                        end;
                     end
                     else
                     begin
                        if (indgratif > -1) then
                        begin
                          CodGLeba.Diarias_ADC := CodGLeba.Diarias_ADC   + ( oCodigo.Horas_Efetivas * (ogratifica.perc_diaria/100));
                          DiaCodigo.Diarias_ADC := DiaCodigo.Diarias_ADC + ( oCodigo.Horas_Efetivas *  (ogratifica.perc_diaria/100));
                        end;
                        CodGLeba.Horas_Efetivas := CodGLeba.Horas_Efetivas + oCodigo.Horas_Efetivas;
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
                ovet3.Dados[j-1] := DiaCodigo;
             end;

             oGleba.Semana[i] := CodGleba;
             oTRab.Vet2.Objects[ind_Gleba] := TObjGleba(oGleba);

          end;
             // grava na tabela tempo

          Next;
        end;
        if otrab <> nil then
        begin
          oTRab.Vet3[i] := oVet3;
          ListaTRab.Objects[indtrab] := oTrab;
        end;
      end;
     end;


 end;




{%dddifdef MLSA }
for i := 0 to ( ListaTRab.Count - 1) do
begin
   indTRab := i;
   oTRab := TObjTRab(ListaTrab.Objects[indTrab]);
   for n := 0 to Campo_mov.Count - 1 do
   begin
      oPonto := TObjPOnto(Campo_Mov[n]);
      oVet3  := TObjVet3(oTRab.Vet3[n]);
      oVet3.Ponto := '';

      for j := oPonto.DiaInicial to oPonto.DiaFinal do
      begin
          DiaCodigo := ovet3.Dados[j-1];
          with DiaCodigo do
          begin
             if High(VetCod) = 0 then
                oVet3.Ponto := oVet3.Ponto + completeDireita(VetCod[0],2)
             else
             if Diarias <> 0 then
             begin
                if Diarias = 8 then
                begin
                  tret := false;
                  for z := Low(VetCod) to High(VetCod) do
                     if completeDireita(VetCod[z],2) = 'R ' then
                     begin
                         tret := true;
                         break;
                     end;
                   if not tret then
                     oVet3.Ponto := oVet3.Ponto + 'X '
                   else
                     oVet3.Ponto := oVet3.Ponto + 'R ';
                end
                else
                begin
                   tret := false;
                   for w := 0 to TabCodigo.Count -1 do
                   begin
                      if (TCLTCodigo(TabCodigo[w]).Diarias = Diarias) then
                      begin
                         oVet3.Ponto := oVet3.Ponto + TCLTCodigo(TabCodigo[w]).Indcod;
                         tret := true;
                         break;
                       end
                   end;
                   if (tret = false) then
                   begin
                       if (Diarias > 8) then oVet3.Ponto := oVet3.Ponto + 'X+'
                       else
                       begin
                          ShowMessage('Nao Identificado Simbolo para Horas PAgas:');
                          oVet3.Ponto := oVet3.Ponto + '? ';
                       end;
                   end;
                end;
             end
             else
             begin
                for z := Low(VetCod) to High(VetCod) do
                if VetCod[z] <> 'R ' then
                begin
                   ovet3.Ponto := oVet3.Ponto + VetCod[z];
                   break;
                end;
             end;
          end;
      end;
   end;
end;

{%DDDendif}


end;

function TAtualizaFolha.PegQuantidade(tquadra,tcodser,tnum:string;dtaponto,dtafim:tdate):double;
var
tunid, tcult : string;
begin
 result := 0;
 if trim(tquadra) = '' then exit;
 if trim(tcodser) = '' then exit;
 tunid := oservico.ServicoUnid(tcodser);
 if trim(tnum) <> '' then  tcult := omodelo.ModeloCultura(tnum);
 if (copy(tunid,1,2) = 'PL') and (trim(tcult) <> '') then
    result := PegPlantas(dircampotrabalho,tquadra,tcult)
 else
   if (copy(tunid,1,3) = 'TAR')  then
       result := ptRound((2.333 * PegHectares(dircampotrabalho,tquadra)),4)
 else
    if (copy(tunid,1,2) = 'CX')  then
       result := PegCaixas(dircampotrabalho,tquadra,dtaponto,dtafim);
end;







function TAtualizaFolha.Atualiza_Tarefa:Boolean;
var
i, j, z : integer;
tdemi : boolean;
oTarefa : TObjTarefa;
oCentro : TObjCentro;
tipo_avulso : boolean;
adocltfolha : TAdoDataSet;
str : string;
begin

{  for i := 0 to campo_mov.Count - 1 do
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




function TAtualizaFolha.Atualiza_Folha:Boolean;
var
totalfolha: double;
ndias_periodo,dias_uteis, dias_trab, i, j,z,w : integer;
esta_em_ferias : boolean;
tponto : string;
Vet_Horas, Vet_Salario : TCLTGLEBA;
Vet_reg, Vet_SalEduc : TList; // retorno dos registros gravados e para finalizar gravando os salrios educacao
tdias,tsal, tdep, dia_real : double;
tdemi : Boolean;
tultAtual : TDateTime;
pivot : TBookMark;
teduc, tterc , reduc , rterc,  maiorrat, trateio : double;
adoDelete : TAdoCOmmand;
adocltcad : TAdoDataSet;
str:string;
begin

adocltcad := TAdoDataSet.Create(nil);
Vet_SalEduc := TList.Create;


vet_Salario := TCLTGLeba.Create;
with vet_Salario do begin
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
for i := 0 to campo_mov.Count - 1 do
    dias_uteis := Dias_Uteis + TobjPonto(Campo_mov).Ndias;

adoDelete := TAdoCOmmand.Create(nil);

str := 'DELETE FROM CLTFOLHA WHERE (MONTH(DATA) = '+formatDateTime('mm',fim)+ ') AND ' +
          ' (YEAR(DATA) = '+formatDateTime('yyyy',fim)+ ') AND ((TIPO = ''D'') OR (TIPO = NULL))';

result := true;
AdoDelete.ConnectionString := 'Provider=VFPOLEDB.1;Data Source ='+dircampotrabalho+';';
AdoDelete.CommandText := str;
   try
     try
        AdoDelete.Execute;
     except
       result := False;
     end;
   finally
      AdoDelete.Destroy;
   end;
if not result  then exit;


str := 'SELECT * FROM CLTFOLHA WHERE (MONTH(DATA) = '+formatDateTime('mm',fim)+ ') AND ' +
          ' (YEAR(DATA) = '+formatDateTime('yyyy',fim)+ ') AND ((TIPO = ''D'') OR (TIPO = NULL))';

AdocltFolhaGeral := AdoQuery(dircampotrabalho,str);
// Tende a evoluir para 15 dias


ndias_periodo := round(fim - inicio) + 1;


//tperc :=   ptROUND(( perc_adiant / ((dias_uteis/ndias_periodo)*100)), 5);



totalfolha := 0;

// Tende a evoluir para 15 dias



for i := 0 to (ListaTRab.Count - 1) do
begin
  indTRab := i;


  esta_em_ferias := false;
  tponto := '';
{%dddifdef MLSA}
  with TObjTRab(ListaTrab.Objects[i]) do
     for j := 0 to Vet3.Count - 1 do
        with TObjVet3(Vet3[j]) do
           tponto := tponto + ponto;
{%dddendif}

  Vet_Horas := EsteMesHoras;

  tdias := ptROUND((vet_horas.Diarias/8),2);

  if (tdias <> 0) or  (tponto <> '') or (vet_horas.HorasFE <> 0) or (vet_horas.Diarias_ADC <> 0) or (vet_horas.GRATIF_ADC <> 0)or
      (vet_horas.Horas50 <> 0) or    (vet_horas.Horas100 <> 0) or (tponto <> '') then
  begin
     tsal := 0;
     tdemi := false;
     tdep := 0;
     dias_trab := 0;
     str:= 'SELECT CODCAD,DEMI,ADMI,SALBASE,ULT_ATUAL,GLECAD FROM CLTCAD WHERE CODCAD = '''+ListaTRab.Strings[indtrab]+'''';
     adocltcad := AdoQuery(dircampotrabalho,str);
     with adocltcad do
     begin
        if active = false then active := true;
        First;
        if not eof then
        begin
          if not fieldbyName('DEMI').isNull then
             if  (fieldbyName('DEMI').asDateTime <= inicio) then
                tdemi := true
             else
                if ((fieldbyName('DEMI').asDateTime <= fim) and
                   (fieldbyName('DEMI').asDateTime >= inicio)) then
                    dias_trab := Round(fieldbyName('DEMI').asDateTime - inicio)+1;
          if (fieldbyName('ADMI').asDateTime  > fim) then
             continue;
          if not tdemi then
          begin
             if FieldbyName('SALBASE').isNull then
             begin
                edit;
                FieldbyName('SALBASE').asFloat := 1;
                post;
             end;
              if FieldbyName('ULT_ATUAL').ISNULL then
                 tultAtual :=  FieldbyName('ADMI').asDateTime
              else
                 tultAtual := FieldbyName('ULT_ATUAL').asDateTime;
              if (FieldbyName('CODCAD').asString = '8048') then
                 tultAtual := FieldbyName('ADMI').asDateTime;

             tsal :=  ptRound((Descubra_Salbase(FieldbyName('CODCAD').asString,fieldbyName('SALBASE').asFloat,tultatual
                ,fim)  * salmin),2);

             if (fieldbyName('ADMI').asDateTime  > inicio) then
                dias_trab := round((fim - fieldbyName('ADMI').asDateTime)) + 1
          end;
        end
        else
          continue;
     end;

        // para os nao demitidos
     dia_real := ptROUND(tsal/ndias_periodo,4);

          // calculo de horas extras simples (ou seja trabalho no domingo e feriados)
   with vet_Salario do begin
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

     vet_salario.Diarias := ptROUND((( vet_horas.Diarias/8) * dia_real),2);        // horas normais
    if (vet_horas.Diarias_ADC > 0) then
     begin
        vet_salario.Diarias_ADC := ptROUND((( vet_horas.Diarias_ADC/8) * dia_real),2);
     end;
     if (vet_horas.GRATIF_ADC > 0) then
     begin
        vet_salario.Diarias_ADC := vet_salario.Diarias_ADC + vet_horas.GRATIF_ADC;
     end;

     vet_salario.HorasFe := Domingo_Hextra(vet_Horas.HorasFe,tsal);        // horas em feriados
     vet_salario.Horas50 := Normal_HExtra(vet_Horas.Horas50,tsal);        // horas extra 50 %
     if (fim < strtodate('01/01/2012')) then
     begin
         vet_Salario.Horas100 := Noturno_HExtra(vet_Horas.Horas100,tsal);       // horas extra 100 %
     end
     else
     begin
         if ((vet_horas.DiariasN + vet_horas.HOrasFeN+vet_horas.Horas50N) > 0) then
         begin

            vet_salario.DiariasN := ptROUND((( vet_horas.DiariasN/8) * dia_real),2);        // horas normais
            vet_salario.HorasFeN := Domingo_Hextra(vet_Horas.HorasFeN,tsal);        // horas em feriados
            vet_salario.Horas50N := Normal_HExtra(vet_Horas.Horas50N,tsal);
            //caculo do adcional noturno                                          // horas extra 50 %
            vet_Salario.Horas100 := ptRound(((vet_salario.DiariasN+vet_salario.HorasFeN+vet_salario.Horas50N)*0.25),2);
         end;
     end;
     vet_reg := Grave_Real_Corrente(Vet_salario,Vet_horas,adocltcad.FieldbyName('GLECAD').asString,tponto,tsal,dia_real,
          ndias_periodo,dias_trab);
     totalfolha := (totalfolha + vet_salario.Diarias+vet_salario.Diarias_Adc+vet_salario.HorasFe+vet_salario.Horas50+vet_salario.Horas100);
     if vet_reg.Count > 0 then
     begin
         for j:= 0 to vet_reg.Count - 1 do
         begin
             Vet_SalEduc.Add(vet_reg[j]);

         end;
     end;
  end;
end;

with adocltfolhageral do
if totalfolha <> 0 then   // gravacao do salario educacao
begin
   teduc := ptROUND(TotalFolha * 0.025,2);
   tterc := ptROUND(TotalFolha * 0.002,2);
   reduc := teduc;
   rterc := tterc;
   pivot := nil;
   maiorrat := 0;
   for j:= 0 to vet_SalEduc.Count - 1 do
   begin
      GotoBookMark(vet_SalEduc[j]);
      trateio := ((FieldByName('SALARIO').AsFloat + FieldByName('GRATIF').AsFloat +FieldByName('VLR_HXA').AsFloat + FieldByName('VLR_HXS').AsFloat +
            FieldByName('VLR_HXN').AsFloat)/totalfolha);
      edit;
      FieldbyName('EDUC').asFloat       := ptRounD( trateio * teduc,2);
      FieldbyName('TERC').asFloat     := ptRounD( trateio * tterc,2);
      FieldbyName('TIPO').asstring     := 'D';
      post;
      reduc := reduc - FieldbyName('EDUC').asFloat;
      rterc := rterc - FieldbyName('TERC').asFloat;
      if trateio > maiorrat then
      begin
         maiorrat := trateio;
         pivot    := GetBookMark;
      end;
   end;
   if pivot <> nil then
   begin
      GotoBookMark(Pivot);
      edit;
      if reduc <> 0 then
         FieldbyName('EDUC').asFloat :=FieldbyName('EDUC').asFloat + reduc;

      if rterc <> 0 then
         FieldbyName('TERC').asFloat  := FieldbyName('TERC').asFloat + rterc;
      post;
   end;

end;






for i := 0 to ListaTRab.Count - 1 do
begin
  if ListaTRab.Objects[i] <> nil then
  begin
     for j := 0 to TObjTRab(ListaTRab.Objects[i]).Vet2.Count - 1 do
     begin
        if TObjTRab(ListaTRab.Objects[i]).Vet2.Objects[j] <> nil then
        begin
           for z := 0 to TObjGleba(TObjTRab(ListaTRab.Objects[i]).Vet2.Objects[j]).Semana.Count - 1 do
           begin
               TCLTGLEBA(TObjGleba(TObjTRab(ListaTRab.Objects[i]).Vet2.Objects[j]).Semana[z]).Free;
           end;
           TObjGleba(TObjTRab(ListaTRab.Objects[i]).Vet2.Objects[j]).Free;
        end;
     end;
     for j := 0 to TObjTRab(ListaTRab.Objects[i]).Vet3.Count - 1 do
     begin
        if TObjTRab(ListaTRab.Objects[i]).Vet3[j] <> nil then
        begin
           for z := 0 to TObjVet3(TObjTRab(ListaTRab.Objects[i]).Vet3[j]).Dados.Count - 1 do
           begin
               TDiaCodigo(TObjVet3(TObjTRab(ListaTRab.Objects[i]).Vet3[j]).Dados[z]).Free;
           end;
           TObjVet3(TObjTRab(ListaTRab.Objects[i]).Vet3[j]).Free;
        end;
     end;
     if TobjTRab(ListaTRab.Objects[i]).Vet7 <> nil then  TObjFi(TObjTRab(ListaTRab.Objects[i]).Vet7).Free;
     TObjTRab(ListaTRab.Objects[i]).Free;
  end;
end;
ListaTRab.Clear;


end;


function TAtualizaFolha.Grave_Real_Corrente(SalMes,HorasMes:TCltGleba;tcentro,tponto:string;tsal,dia_real:double;ndias_periodo,dias_trab:integer):TList;
var
ttrab ,  tsetoratual : string;
tdata : TDateTime;
tfgts , tsalario, tsalfam , tinss,tFerias, TDecimo, tsalariorateio, trateio,tIRFONTE,R_IRFONTE : Double;
tFERIAS_INSS,TDECIMO_INSS:double ;

R_Fgts , R_SalFam , R_Inss , R_Ferias, R_Salario,R_DEcimo, maiorrateio : double;

i,  ind_gleba, i_semana , tdepend: integer;
vet_horas, vet_salario,  vet_tot,  RSALMES,oCLTGLEBA  : TCltGleba;
Tfgts_Fe, RFgts_fE ,Tfgts_Dec, RFgts_Dec , TMulta_FGTS, RMulta_Fgts: double;
 tcampo : string;
HorasEfetivas, Reg_HXS, Reg_HXA,Reg_HXN, Reg_Centro,Reg_SAlario, Vet_reg,Reg_Gratif : Tlist;

oTRab : TObjTRab;
oGleba : TObjGleba;
regPivot : TBookMark;

ovaloresFerias:TobjFerias;

InssSalContrib : double;

begin

result := TList.Create;
Reg_HXS := TList.Create;
Reg_HXA := TList.Create;
Reg_HXN := TList.Create;
Reg_Centro := TList.Create;
Reg_SAlario := TList.Create;
Reg_Gratif := TList.Create;


if (ListaTRab[indTRab] = '8747') then
   InssSalContrib := 0;

if (SalMes.Diarias + SalMes.Diarias_ADC  +SalMes.HorasFe + SalMes.Horas50 + SalMes.Horas100) = 0 then
begin
   with adocltfolhageral do
   begin
      append;
      FieldbyName('TRAB').asString    := ListaTRab[IndTRab];
      FieldbyName('DATA').asDAteTime  := fim;
      FieldbyName('CENTRO').asString  := tcentro;
      FieldbyName('SETOR').asString   := SetorAtualData(dircampotrabalho,tcentro,fim);
      FieldbyName('PONTO').asString   := tponto;
      post;
      Result.Add(GetBookMark);
   end;
   exit;
end;

RSalMes := TCLTGleba.Create;
Vet_Tot := TCLTGleba.Create;
vet_horas := TCLTGleba.Create;
vet_salario := TCLTGleba.Create;


RSalMes.Diarias := SalMes.Diarias;
RSalMes.HorasFe := SalMes.HorasFe;
RSalMes.Horas50 := SalMes.Horas50;
RSalMes.Horas100 := SalMes.Horas100;
RSalMes.Diarias_ADC := SalMes.Diarias_ADC;


with vet_tot do begin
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

for i := 0 to Campo_mov.Count - 1 do
begin
   oCltGleba := EstaSemanaHoras(i);
   with oCLTGLeba do begin
     if VlrDiaria = 0 then  VlrDiaria := dia_real;
     Diarias :=  ptRound(((Diarias/8) * vlrDiaria),2);
     Diarias_ADC :=  ptRound(((Diarias_ADC/8) * vlrDiaria),2);
     if (GRATIF_ADC > 0) then
         Diarias_ADC := Diarias_Adc + gratif_ADC;
   end;
   HorasEfetivas.Add(ocltGleba);
end;

// parte do salario ganho sem que tenha sido efetivamente trabalhado
// ?? est'a incompleto deverias considerar as horas efetivamente trabalhadas incluindo extra
tsalariorateio := 0;
for i := 0 to HorasEfetivas.Count - 1 do
begin
   oCltGleba := HorasEfetivas[i];
   with oCLTGLeba do begin
     if Horas_Efetivas <>  0 then
        tsalariorateio :=  tsalariorateio + Diarias;
   end;

end;
 tsalarioRateio  := (RSalMes.Diarias - tsalariorateio);
 if tsalarioRateio < 0 then tsalarioRateio := 0;

oTRab := TObjTRab(ListaTRab.Objects[IndTRab]);

// calcule os valores de salario para cada centro de resultado
for ind_gleba := 0 to oTRab.Vet2.Count - 1 do   // para cada gleba/bloco/setor
begin
   oGleba := TObjGleba(oTRab.Vet2.Objects[ind_gleba]);
   with vet_horas do begin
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
   with vet_Salario do begin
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
   for i_semana := 0 to oGleba.Semana.Count - 1 do
   begin
       ocltGleba := TCLTGleba(oGleba.Semana[i_semana]);
       vet_horas.Horas_Efetivas := vet_horas.Horas_Efetivas + ocltGleba.Horas_Efetivas;
   end;

   for i_semana := 0 to oGleba.Semana.Count - 1 do
   begin
      ocltGleba := TCLTGleba(oGleba.Semana[i_semana]);
      with oCLTGleba do
      begin
         vet_horas.Diarias := vet_horas.Diarias + Diarias;
         vet_horas.Diarias_ADC := vet_horas.Diarias_ADC + Diarias_ADC;
         vet_horas.GRATIF_ADC := vet_horas.GRATIF_ADC + GRATIF_ADC;
         vet_horas.HorasFe := vet_horas.HorasFe + HorasFe;
         vet_horas.Horas50 := vet_horas.Horas50 + Horas50;
         vet_horas.DiariasN := vet_horas.DiariasN + DiariasN;
         vet_horas.HorasFeN := vet_horas.HorasFeN + HorasFeN;
         vet_horas.Horas50N := vet_horas.Horas50N + Horas50N;

         vet_horas.Horas100 := vet_horas.Horas100 + Horas100;
         vet_horas.quant := vet_horas.Quant + Quant;
         if VlrDiaria = 0 then  VlrDiaria := dia_real;
         Vet_Salario.Diarias :=  Vet_Salario.Diarias + ptRound(((Diarias/8) * vlrDiaria),2);
         Vet_Salario.Diarias_ADC :=  Vet_Salario.Diarias_ADC + ptRound(((Diarias_ADC/8) * vlrDiaria),2);
         Vet_Salario.Diarias_ADC :=  Vet_Salario.Diarias_ADC + GRATIF_ADC;
         vet_salario.HorasFe := vet_salario.HorasFe + Domingo_Hextra(HorasFe,tsal);        // horas em feriados
         vet_salario.Horas50 := vet_salario.Horas50 + Normal_HExtra(Horas50,tsal);        // horas extra 50 %
         if (fim < strtodate('01/01/2012')) then
         begin
             vet_Salario.Horas100 := vet_Salario.Horas100 + Noturno_HExtra(Horas100,tsal);       // horas extra 100 %
         end
         else
         begin
          if ((vet_horas.DiariasN + vet_horas.HOrasFeN+vet_horas.Horas50N) > 0) then
         begin
            Vet_Salario.DiariasN :=  Vet_Salario.DiariasN + ptRound(((Diarias/8) * vlrDiaria),2);
            vet_salario.HorasFeN := vet_salario.HorasFeN + Domingo_Hextra(HorasFe,tsal);        // horas em feriados
            vet_salario.Horas50N := vet_salario.Horas50N + Normal_HExtra(Horas50,tsal);        // horas extra 50 %

            //caculo do adcional noturno                                          // horas extra 50 %
            vet_Salario.Horas100 := ptRound((vet_salario.DiariasN+vet_salario.HorasFeN+vet_salario.Horas50N)*0.25,2);
         end;
         end;
      end;

   end;

   if (vet_Salario.Diarias + vet_Salario.Diarias_ADC + vet_Salario.HorasFe + vet_Salario.Horas50 + vet_Salario.Horas100) <> 0 then
   begin
      with adocltfolhageral do
      begin

      append;

      FieldbyName('TRAB').asString    := ListaTRab[indTRab];
      FieldbyName('DATA').asDateTime  := fim;
      FieldbyName('HX').asFloat       := vet_horas.Diarias;
      FieldbyName('SALARIO').asFloat   := vet_salario.Diarias;
      FieldbyName('GRATIF').asFloat   := vet_salario.Diarias_ADC;
      FieldbyName('HXS').asFloat       := vet_horas.HorasFe;
      FieldbyName('VLR_HXS').asFloat   := Vet_salario.HorasFe;
      FieldbyName('HXA').asFloat       := vet_horas.Horas50;
      FieldbyName('VLR_HXA').asFloat   := vet_salario.Horas50;
      FieldbyName('HXN').asFloat       := vet_horas.Horas100;
      FieldbyName('VLR_HXN').asFloat   := vet_salario.Horas100;
      FieldbyName('CENTRO').asString   := oGleba.FAZMOV;
      FieldbyName('QUADRA').asString   := oGleba.BL;
      FieldbyName('NUM_MOD').asString  := oGleba.NUM_MOD;
      FieldbyName('CODSER').asString   := oGleba.CODSER;
      FieldbyName('QUANT').asFloat     := vet_horas.Quant;
      FieldbyName('HEFETIVA').asFloat  := vet_horas.Horas_Efetivas;

      FieldbyName('SETOR').asString    := SetorAtualData(dircampotrabalho,oGleba.FAZMOV,fim);
      post;
      result.Add(GetBookMark);
      with RSalMEs do begin
        Diarias := Diarias - FieldbyName('SALARIO').asFloat;
        Diarias_ADC := Diarias_ADC - FieldbyName('GRATIF').asFloat;
        HorasFe := HorasFe - FieldbyName('VLR_HXS').asFloat;
        Horas50 := Horas50 - FieldbyName('VLR_HXA').asFloat;
        Horas100 := Horas100 -  FieldbyName('VLR_HXN').asFloat;
      end;
      with Vet_Tot do begin
        Diarias := Diarias + FieldbyName('SALARIO').asFloat;
        Diarias_ADC := Diarias_ADC - FieldbyName('GRATIF').asFloat;
        HorasFe := HorasFe + FieldbyName('VLR_HXS').asFloat;
        Horas50 := Horas50 + FieldbyName('VLR_HXA').asFloat;
        Horas100 := Horas100 +  FieldbyName('VLR_HXN').asFloat;
      end;

      Reg_Centro.Add(GetBookMark);
      if FieldbyName('SALARIO').asFloat <> 0 then
         Reg_Salario.Add(GetBookMark);
      if FieldbyName('GRATIF').asFloat <> 0 then
         Reg_Gratif.Add(GetBookMark);
      if FieldbyName('VLR_HXS').asFloat <> 0 then
         Reg_HXS.Add(GetBookMark);
      if FieldbyName('VLR_HXA').asFloat <> 0 then
         Reg_HXA.Add(GetBookMark);
      if FieldbyName('VLR_HXN').asFloat <> 0 then
         Reg_HXN.Add(GetBookMark);

      end;
   end;
end;
with adocltfolhageral do
begin
   if (Reg_Salario.Count > 0) and (RSalmes.Diarias <> 0) then
   begin
       GotoBookMark(reg_salario[Reg_Salario.Count-1]);
       edit;
       FieldbyName('SALARIO').asFloat := FieldbyName('SALARIO').asFloat +  RSalMes.Diarias;
       post;
       vet_tot.Diarias := vet_tot.Diarias +  RSalMes.Diarias;
   end;
   if (Reg_Gratif.Count > 0) and (RSalmes.Diarias_Adc <> 0) then
   begin
       GotoBookMark(reg_GRATIF[Reg_Gratif.Count-1]);
       edit;
       FieldbyName('GRATIF').asFloat := FieldbyName('GRATIF').asFloat +  RSalMes.Diarias_ADC;
       post;
       vet_tot.Diarias_ADC := vet_tot.Diarias_ADC +  RSalMes.Diarias_ADC;
   end;
   if (Reg_HXS.Count > 0) and (RSalmes.HorasFe <> 0) then
   begin
       GotoBookMark(Reg_HXS[Reg_HXS.Count-1]);
       edit;
       FieldbyName('VLR_HXS').asFloat := FieldbyName('VLR_HXS').asFloat +  RSalMes.HorasFe;
       post;
       vet_tot.HorasFe := vet_tot.HorasFe +  RSalMes.HorasFe;
   end;
   if (Reg_HXA.Count > 0) and (RSalmes.Horas50 <> 0) then
   begin
       GotoBookMark(Reg_HXA[Reg_HXA.Count-1]);
       edit;
       FieldbyName('VLR_HXA').asFloat := FieldbyName('VLR_HXA').asFloat +  RSalMes.Horas50;
       post;
       vet_tot.Horas50 := vet_tot.Horas50 +  RSalMes.Horas50;
   end;
   if (Reg_HXN.Count > 0) and (RSalmes.Horas100 <> 0) then
   begin
       GotoBookMark(Reg_HXN[Reg_HXN.Count-1]);
       edit;
       FieldbyName('VLR_HXN').asFloat := FieldbyName('VLR_HXN').asFloat +  RSalMes.Horas100;
       post;
       vet_tot.Horas50 := vet_tot.Horas100 +  RSalMes.Horas100;
   end;
end;

R_Salario := SalMes.Diarias + SalMes.HorasFe + SalMes.Horas50 + SalMes.Horas100 + SalMes.Diarias_ADC;
TSalario  := R_Salario;
TFerias_INSS   := ptROUND( ((TSalario/12)*1.333),2);
TFerias   := TFerias_INSS + ptROUND((0.027*TFerias_INSS),2);
TDecimo_INSS   := ptROUND( (TSalario/12),2);
TDecimo   := TDecimo_INSS + ptROUND((0.027*TDecimo_INSS),2);
/// ENTRAR O CONCEITO DE SALARIO CONTRIBUIÇAO
// O SEJA SE O EMPREGADO NESTE MES TEVE OGOZO DE FERIAS //
// O VALOR DAS FERIAS // O INSS TEM QUE SER RECALCULADO E
// A DIFERENCA LANCADO NO SALARIO CONTRIBUICAO

//if (ListaTRab[IndTRab] = '8347') then
//   TInss     := 0;
TInss     := CalcInss(fim,tsalario);
R_Inss     := TInss;

TIRFONTE  :=CalcIRF(ListaTRab[IndTRab],fim,tsalario,tinss);
R_IRFONTE := TIRFONTE;

//CalcIRF(Fieldbyname('COD').asString,Fieldbyname('GOZO_FIM').asDateTime,FieldbyName('SalContrib').Value,tinss);


TFGTS     := Valor_FGts(TSalario,fim);
R_Fgts     := tfgts;

tsalfam := 0;

IF not Em_Ferias(ListaTRab[indTRab],fim) then
begin
   tdepend := Pesquise_Dep(ListaTRab[indTRab],fim);  // pg_110b.prg
   IF tdepend > 0 then
   begin
      TSalFam   := Calc_SalFam(fim,TSalario,tdepend);
      if dias_trab <> 0 then
         tSalfam := ptRound( (dias_trab/ndias_periodo) * tsalfam ,2);
   end;
end
else
begin
 if (fim >= strtodate('01/04/2009')) then
 begin
   oValoresFerias :=ValoresFerias(ListaTRab[indTRab],fim);
   // verifica se a faixa de contribuição p/ desc.INSS mudou!
   InssSalContrib :=  CalcInss(fim,(ovaloresFerias.Salcontrib + tsalario));
   if (InssSalContrib  >= (ovaloresFerias.INSS + Tinss)) then
   begin // analise a diferença à maior
      InssSalContrib := InssSalContrib - (ovaloresFerias.INSS + Tinss);
      If InssSalContrib > 0.02 then  // se a dif.for maior q 0,02
      begin
         TINSS := TInss + INsssalcontrib;
         R_Inss     := TInss;
      end;
   end
   else
   begin
      tinss := Insssalcontrib - ovaloresferias.INSS;
       R_Inss     := TInss;
   end;
   // calcula se o salario familia mudou de faixa em função do Salario Contrib. (ferias+salario)
   tdepend := Pesquise_Dep(ListaTRab[indTRab],fim);  // pg_110b.prg
   IF tdepend > 0 then
   begin
      TSalFam   := Calc_SalFam(fim,(TSalario+ovaloresFerias.Salcontrib),tdepend);
      if (Tsalfam > ovaloresFerias.SALFAM) then
      begin // diferença a mais pago no SALFAM . OQUE FAZER???
         Tsalfam := (Tsalfam - ovaloresFerias.SALFAM);
      end
      else
        tsalfam := 0;

   end;

 end;
end;

R_SalFam := TsalFam;

R_Ferias  := TFerias;
R_Decimo  := TDecimo;
// provisionamento do fgts sobre a provisao de ferias e decimo
TFgts_Fe  := Valor_Fgts(TFerias_INSS,fim);
RFgts_Fe  := Tfgts_Fe;

TFgts_Dec  := Valor_Fgts(TDecimo_INSS,fim);
RFgts_DEC  := Tfgts_Dec;


tMulta_FGTS := ptROUND( ( (tfgts+tfgts_fe+tfgts_dec)*0.40),2);
rMulta_FGTS := tMulta_FGTS;

maiorrateio := 0;
regPivot := nil;

for i := 0 TO reg_Centro.Count - 1 do
begin
   with adocltfolhageral do
   begin
      GotoBookMark(reg_Centro[i]);
      trateio := (FieldByName('SALARIO').AsFloat + FieldByName('GRATIF').AsFloat + FieldByName('VLR_HXA').AsFloat +
           FieldByName('VLR_HXS').AsFloat +
            FieldByName('VLR_HXN').AsFloat)/tsalario;


   EDIT;
   FieldbyName('FGTS').asFloat       := ptRounD( trateio * tfgts,2);
   FieldbyName('SALFAM').asFloat     := ptRounD( trateio * tsalfam,2);
   FieldbyName('INSS').asFloat       := ptRounD( trateio * tinss,2);
   FieldbyName('IRFONTE').asFloat    := ptRounD( trateio * tirFonte,2);
   FieldbyName('FERIAS').asFloat     := ptRounD( trateio * tferias,2);
   FieldbyName('DECIMO').asFloat     := ptRounD( trateio * tdecimo,2);
   FieldbyName('FGTS_FE').asFloat    := ptRounD( trateio * tfgts_fe,2);
   FieldbyName('FGTS_DEC').asFloat   := ptRounD(trateio * tfgts_dec,2);
   FieldbyName('MULTA_FGTS').asFloat := ptRounD(trateio * tmulta_fgts,2);
   POST;
   IF maiorrateio < trateio then begin
      maiorrateio := trateio;
      regPivot := GetBookMark;
   end;
   R_FGTS := R_FGTS - FieldbyName('FGTS').asFloat;
   R_SALFAM := R_SALFAM - FieldbyName('SALFAM').asFloat;
   R_INSS := R_INSS  - FieldbyName('INSS').asFloat;
   R_IRFONTE := R_IRFONTE  - FieldbyName('IRFONTE').asFloat;
   R_FERIAS := R_FERIAS  -FieldbyName('FERIAS').asFloat;
   R_DECIMO := R_DECIMO  - FieldbyName('DECIMO').asFloat;
   RFGTS_FE := RFGTS_FE - FieldbyName('FGTS_FE').asFloat;
   RFGTS_DEC := RFGTS_DEC - FieldbyName('FGTS_DEC').asFloat;
   RMULTA_FGTS := RMULTA_FGTS - FieldbyName('MULTA_FGTS').asFloat;
   end;
END;


if regPivot <> nil then
begin
   with adocltfolhageral do
   begin
      GotoBookMark(regPivot);
      Edit;
      FieldbyName('FGTS').asFloat := FieldbyName('FGTS').asFloat  + R_Fgts;
      FieldbyName('INSS').asFloat := FieldbyName('INSS').asFloat + R_Inss;
      FieldbyName('IRFONTE').asFloat := FieldbyName('IRFONTE').asFloat + R_IRFONTE;
      FieldbyName('SALFAM').asFloat :=FieldbyName('SALFAM').asFloat  + R_SalFam;
      FieldbyName('FERIAS').asFloat :=FieldbyName('FERIAS').asFloat  + R_Ferias;
      FieldbyName('DECIMO').asFloat :=FieldbyName('DECIMO').asFloat    + R_Decimo;
      FieldbyName('FGTS_FE').asFloat := FieldbyName('FGTS_FE').asFloat   + Rfgts_fe;
      FieldbyName('FGTS_DEC').asFloat := FieldbyName('FGTS_DEC').asFloat  + Rfgts_dec;
      FieldbyName('MULTA_FGTS').asFloat := FieldbyName('MULTA_FGTS').asFloat + RMulta_Fgts;
      FieldbyName('PONTO').asString := tponto;
      post;
      FreeBookMark(regPivot);
   end;
end;

Reg_HXS.destroy;
Reg_HXA.destroy;
Reg_HXN.destroy;
Reg_Centro.destroy;
Reg_SAlario.destroy;
Reg_Gratif.destroy;

end;


function TAtualizaFolha.Pesquise_IRDep(tcod:string;tdata:TDateTime):integer;
var
ano,mes,dia , anoH,mesH,DiaH:word;
dataano : TDate;
ndep : integer;
adoIrDepend : TAdoDataSet;
str:string;
begin
result := 0;
dataano := 0;
ndep := 0;

adoIrDepend := TAdoDataSet.Create(nil);
str := 'SELECT * FROM IRDEPEND WHERE CODCAD = '''+tcod+'''';
adoIrDepend := AdoQuery(dircampotrabalho,str);
with adoIrDepend do
begin
 First;
 while not eof  do
 begin
     if (FieldbyNAme('DATA').isNull) or
       ( formatDateTime('yyyymm', FieldbyNAme('DATA').asDateTime) > formatDateTime('yyyymm',tdata) ) then
     begin
        next;
        continue;
     end;
     dataano := FieldbyNAme('DATA').asDatetime;
     ndep :=  FieldbyNAme('NDEPEND').asInteger;
     next;
 end;

 if dataano <> 0 then
    result := ndep;

end;
end;




function TAtualizaFolha.Pesquise_Dep(tcod:string;tdata:TDateTime):integer;
var
ano,mes,dia , anoH,mesH,DiaH:word;
data14ano : TDate;
adocltfilhos : TAdoDataSet;
str:string;

begin
result := 0;
DecodeDate(tdata,anoH,mesH,diaH);

adocltfilhos := TAdoDataSet.Create(nil);
str := 'SELECT * FROM CLTFILHO WHERE CODCAD = '''+tcod+'''';
adocltfilhos := AdoQuery(dircampotrabalho,str);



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


end;




function TAtualizaFolha.Atualiza_Adiant:Boolean;
var
 tperc , tvl: double;
ndias_periodo,dias_uteis, i, j : integer;
esta_em_ferias : boolean;
tponto : string;
Vet_Horas, Vet_Salario : TCLTGLEBA;

tdias,tsal, tdep, dias_trab, dia_real : double;
tdemi : Boolean;
tultAtual : TDateTime;
adoDelete :TAdoCOmmand;
adocltcad:TAdoDAtaSet;
//adocltAdiant:TAdoDAtaSet;
str:string;
begin
vet_Salario := TCLTGLeba.Create;
with vet_Salario do begin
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
for i := 0 to campo_mov.Count - 1 do
   dias_uteis := Dias_Uteis + TobjPonto(Campo_mov[i]).Ndias;


adoDelete := TAdoCOmmand.Create(nil);

str := 'DELETE FROM CLTADIAN WHERE (MONTH(DATA) = '+formatDateTime('mm',fim)+ ') AND ' +
          ' (YEAR(DATA) = '+formatDateTime('yyyy',fim)+ ') AND ((TIPO = ''D'') OR (TIPO = NULL))';

result := true;
AdoDelete.ConnectionString := 'Provider=VFPOLEDB.1;Data Source ='+dircampotrabalho+';';
AdoDelete.CommandText := str;
   try
     try
        AdoDelete.Execute;
     except
       result := False;
     end;
   finally
      AdoDelete.Destroy;
   end;
if not result  then exit;


str := 'SELECT * FROM CLTADIAN WHERE (MONTH(DATA) = '+formatDateTime('mm',fim)+ ') AND ' +
          ' (YEAR(DATA) = '+formatDateTime('yyyy',fim)+ ') AND ((TIPO = ''D'') OR (TIPO = NULL))';

AdocltFolhaGeral := AdoQuery(dircampotrabalho,str);



// Tende a evoluir para 15 dias


ndias_periodo := round(UltimodiaMes(fim) - inicio) + 1;


tperc :=   ptROUND(( perc_adiant / ((dias_uteis/ndias_periodo)*100)), 5);





for i := 0 to (ListaTRab.Count - 1) do
begin
  indTRab := i;
  if  Em_Ferias(ListaTRab[indTRab],fim) then
  begin
    continue;
  end;
  esta_em_ferias := false;
  tponto := '';
  with TObjTRab(ListaTrab.Objects[i]) do
     for j := 0 to Vet3.Count - 1 do
        with TObjVet3(Vet3[j]) do
           tponto := tponto + ponto;


  Vet_Horas := EsteMesHoras;

  tdias := ptROUND((vet_horas.Diarias/8),2);

  if (tdias <> 0) or  (tponto <> '') or (vet_horas.HorasFE <> 0) or (vet_horas.Diarias_ADC <> 0) or
      (vet_horas.Horas50 <> 0) or    (vet_horas.Horas100 <> 0)  then
  begin
     tsal := 0;
     tdemi := false;
     tdep := 0;
     dias_trab := 0;
     str:= 'SELECT CODCAD,DEMI,ADMI,SALBASE,ULT_ATUAL,GLECAD FROM CLTCAD WHERE CODCAD = '''+ListaTRab.Strings[indtrab]+'''';
     adocltcad := AdoQuery(dircampotrabalho,str);
     with adocltcad do
     begin
        if active = false then active := true;
        First;
        if not eof then
        begin
          if not fieldbyName('DEMI').isNull then
             if  (fieldbyName('DEMI').asDateTime <= datadigitada) then
                tdemi := true
             else
                dias_trab := Round(fieldbyName('DEMI').asDateTime - inicio)+1;
          if not tdemi then
          begin
             if FieldbyName('SALBASE').isNull then
             begin
                edit;
                FieldbyName('SALBASE').asFloat := 1;
                post;
             end;
              if FieldbyName('ULT_ATUAL').ISNULL then
                 tultAtual :=  FieldbyName('ADMI').asDateTime
              else
                 tultAtual := FieldbyName('ULT_ATUAL').asDateTime;

              tsal :=  ptRound((Descubra_Salbase(FieldbyName('CODCAD').asString,fieldbyName('SALBASE').asFloat,tultatual
                 ,fim)  * salmin),2);

            // tcentro := FieldbyName('GLECAD').asString;

          //   tdep := Pesquise_Dep(BVetores[1,BaTual],fim)
             if (fieldbyName('ADMI').asDateTime  > inicio) then
                dias_trab := round((fim - fieldbyName('ADMI').asDateTime)) + 1
          end;
        end
        else
          continue;
     end;
        // para os nao demitidos
     dia_real := ptROUND(tsal/ndias_periodo,4);

          // calculo de horas extras simples (ou seja trabalho no domingo e feriados)

   with vet_Salario do begin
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

     vet_salario.Diarias := ptROUND((( vet_horas.Diarias/8) * dia_real),2);        // horas normais

     if (vet_horas.Diarias_ADC > 0) then
     begin
        vet_salario.Diarias_ADC := ptROUND((( vet_horas.Diarias_ADC/8) * dia_real),2);

     end;
     if (vet_horas.GRATIF_ADC > 0) then
     begin
        vet_salario.Diarias_ADC := vet_salario.Diarias_ADC + vet_horas.GRATIF_ADC;
     end;

     vet_salario.Diarias := vet_salario.Diarias + vet_salario.Diarias_ADC;

     vet_salario.HorasFe := Domingo_Hextra(vet_Horas.HorasFe,tsal);        // horas em feriados
     vet_salario.Horas50 := Normal_HExtra(vet_Horas.Horas50,tsal);        // horas extra 50 %
     if (fim < strtodate('01/01/2012')) then
     begin
         vet_Salario.Horas100 := Noturno_HExtra(vet_Horas.Horas100,tsal);       // horas extra 100 %
     end
     else
     begin
         if ((vet_horas.DiariasN + vet_horas.HOrasFeN+vet_horas.Horas50N) > 0) then
         begin

            vet_salario.DiariasN := ptROUND((( vet_horas.DiariasN/8) * dia_real),2);        // horas normais
            vet_salario.HorasFeN := Domingo_Hextra(vet_Horas.HorasFeN,tsal);        // horas em feriados
            vet_salario.Horas50N := Normal_HExtra(vet_Horas.Horas50N,tsal);
            //caculo do adcional noturno                                          // horas extra 50 %
            vet_Salario.Horas100 := ptRound((vet_salario.DiariasN+vet_salario.HorasFeN+vet_salario.Horas50N)*0.25,2);
         end;
     end;


     tvl := vet_salario.Diarias+vet_salario.HorasFe+vet_salario.Horas50+vet_salario.Horas100;


     with AdocltFolhaGeral do
     begin
       Append;
       FieldbyName('TRAB').asString  := ListaTRab.Strings[indtrab];
       FieldbyName('DATA').asDateTime := DataDigitada;
       FieldbyName('HX').asFloat := vet_Horas.Diarias;
       FieldbyName('TIPO').asString := 'D';
       FieldbyName('CENTRO').asString := adocltcad.FieldbyName('GLECAD').asString;
       FieldbyName('SETOR').asString := SetorAtualData(dircampotrabalho,FieldbyName('CENTRO').asString,datadigitada);
       FieldbyName('PONTO').asString  := tponto;
       if ((dias_uteis > ( vet_horas.Diarias/8)) and
           (tperc > 1)) then
          FieldbyName('ADIANT').asFloat := ptROUND( (tvl *  0.92) ,2)
       else
          FieldbyName('ADIANT').asFloat := ptROUND( (tvl *  tperc) ,2);

       post;
     end;
  end;
end;

end;






function TAtualizaFolha.ValoresFerias(ttrab:string;fim:TdateTime):TobjFerias;
var
adoferias :TAdoDAtaSet;
str:string;
begin
result.Ferias := false;
result.Salcontrib :=0;
result.INSS := 0;
str := 'SELECT * FROM FERIAS WHERE COD = '''+ttrab+''' AND '+
    '(month(GOZO_INI) = '+formatDateTime('mm',fim)+') AND '+
     '(year(GOZO_INI) = '+formatDateTime('yyyy',fim)+') ';
adoferias := AdoQuery(dircampotrabalho,str);
with adoferias do
begin
  if not active then active := true;
   First;
  if not Eof  then
  begin
     result.Ferias := true;
     result.Salcontrib := fieldbyname('VLR').AsFloat+fieldbyname('TERCVLR').AsFloat;
     result.INSS := fieldbyname('INSS').AsFloat;
     result.SALFAM := fieldbyName('SALFAM').asFloat;
  end;
//  active := false;
end;
end;


function TAtualizaFolha.valor_FGts(salario:double;tdata:TDateTime):double;
begin
result := fgts;
if result <> 0 then  result := pttruncRound(((result/100)*salario),2);

end;


function TAtualizaFolha.Vlr_SalMensal(diariaGlobal,tsal:double):TCLTGleba;
var
i, j : integer;
CodGleba : TCLTGLEBA;
oTRab : TObjTRab;
oGleba : TObjGleba;
begin
result := TCLTGleba.Create;
with result do begin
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
if IndTrab = -1 then exit;
oTRab := TObjTRab(ListaTrab.Objects[indTrab]);
for j := 0 to oTrab.Vet2.Count -1  do
begin
   oGleba := TObjGleba(oTrab.Vet2.Objects[j]);
   for i := 0 to oGleba.Semana.Count - 1 do
   begin
    CodGleba := TCLTGLEBA(oGleba.Semana[i]);
    if CodGLeba.VlrDiaria = 0 then
          CodGLeba.VlrDiaria := DiariaGlobal;
    result.Diarias := result.diarias + ptRound(((CodGLeba.Diarias/8)*CodGLeba.VlrDiaria),2);
    result.HorasFe := result.HorasFe + Domingo_HExtra(CodGLeba.HorasFe,tsal);
    result.Horas50 := result.Horas50 + Normal_HExtra(CodGLeba.Horas50,tsal);
    if (self.fim < strtodate('01/01/2012')) then
    begin
        result.Horas100 := result.Horas100 + Noturno_HExtra(CodGLeba.Horas100,tsal);
    end
    else
    begin
         if ((CodGLeba.DiariasN +  CodGLeba.HorasFeN + CodGLeba.Horas50N) > 0) then
         begin
           result.DiariasN := result.diariasN + ptRound(((CodGLeba.DiariasN/8)*CodGLeba.VlrDiaria),2);
           result.HorasFeN := result.HorasFeN + Domingo_HExtra(CodGLeba.HorasFeN,tsal);
           result.Horas50N := result.Horas50N + Normal_HExtra(CodGLeba.Horas50N,tsal);
           result.Horas100 := ptRound( (result.DiariasN+result.HorasFeN+result.Horas50N)*0.25,2);
        end;
    end;
    result.Horas_Efetivas := result.Horas_Efetivas +CodGLeba.Horas_Efetivas;
  end;
end;

end;

function TAtualizaFolha.EsteMEsHoras:TCLTGleba;
var
i, indgleba : integer;
CodGLeba : TCLTGLEBA;
oTRab : TObjTRab;
oGleba : TObjGleba;

begin
result := TCLTGleba.Create;
oGleba := nil;
with result do begin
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
  vlrdiaria := 0;
  quant := 0;
end;
if IndTrab = -1 then exit;
oTRab := TObjTRab(ListaTrab.Objects[indTrab]);
for indgleba := 0 to (oTrab.Vet2.Count -1)  do
begin
   oGleba := TObjGleba(oTrab.Vet2.Objects[indgleba]);
   for i := 0 to oGleba.Semana.Count - 1 do
   begin
    CodGleba := TCLTGLEBA(oGleba.Semana[i]);
    result.Diarias := result.diarias + CodGLeba.Diarias;
    result.Diarias_ADC := result.diarias_ADC + CodGLeba.Diarias_ADC;
    result.GRATIF_ADC := result.GRATIF_ADC + CodGLeba.GRATIF_ADC;
    result.HorasFe := result.HorasFe + CodGLeba.HorasFe;
    result.Horas50 := result.Horas50 + CodGLeba.Horas50;
    result.DiariasN := result.diariasN + CodGLeba.DiariasN;
    result.HorasFeN := result.HorasFeN + CodGLeba.HorasFeN;
    result.Horas50N := result.Horas50N + CodGLeba.Horas50N;

    result.Horas100 := result.Horas100 + CodGLeba.Horas100;
    result.Horas_Efetivas := result.Horas_Efetivas +CodGLeba.Horas_Efetivas;
  end;
end;

end;

function TAtualizaFolha.EstaSemanaHoras(n:integer):TCLTGleba;
var
i, j : integer;
CodGLeba : TCLTGLEBA;
oTRab : TObjTRab;
oGleba : TObjGleba;

begin
result := TCLTGleba.Create;
with result do begin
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
  vlrdiaria := 0;
  quant := 0;
end;
if IndTrab = -1 then exit;
oTRab := TObjTRab(ListaTrab.Objects[indTrab]);
for j := 0 to oTrab.Vet2.Count -1  do
begin
   oGleba := TObjGleba(oTrab.Vet2.Objects[j]);
   if n > (oGleba.Semana.Count - 1) then exit;
   CodGleba := TCLTGLEBA(oGleba.Semana[n]);
   result.Diarias := result.diarias + CodGLeba.Diarias;
   result.Diarias_ADC := result.diarias_ADC + CodGLeba.Diarias_ADC;
   result.GRATIF_ADC := result.GRATIF_ADC + CodGLeba.GRATIF_ADC;
   result.HorasFe := result.HorasFe + CodGLeba.HorasFe;
   result.Horas50 := result.Horas50 + CodGLeba.Horas50;
   result.DiariasN := result.diariasN + CodGLeba.DiariasN;
   result.HorasFeN := result.HorasFeN + CodGLeba.HorasFeN;
   result.Horas50N := result.Horas50N + CodGLeba.Horas50N;

   result.Horas100 := result.Horas100 + CodGLeba.Horas100;
   result.Horas_Efetivas := result.Horas_Efetivas +CodGLeba.Horas_Efetivas;
   result.VlrDiaria := CodGLeba.VlrDiaria;
end;

end;


function TAtualizaFolha.Domingo_HExtra(thoras,tsal:double):double;
begin
if thoras = 0 then
   result := 0
else
begin
   if (self.inicio < strtodate('01/01/2012')) then
       result := ptRound((thoras * (tsal/240)),2)
   else
      result := ptRound((thoras * ((tsal/220) * 2.0)),2);
end;
end;

function TAtualizaFolha.Normal_HExtra(thoras,tsal:double):double;
begin
if thoras = 0 then
   result := 0
else
   result := ptRound((thoras * ((tsal/220) * 1.5)),2);
end;

{%ifdef MLSA}
function TAtualizaFolha.Noturno_HExtra(thoras,tsal:double):double;
begin
if thoras = 0 then
   result := 0
else
   result := ptRound((thoras * ((tsal/220) * 2.25)),2);
end;
{%else}
{function TAtualizaFolha.Noturno_HExtra(thoras,tsal:double):double;
begin
if thoras = 0 then
   result := 0
else
   result := ptRound((thoras * ((tsal/220) * 2)),2);
end;
{%endif}


function TAtualizaFolha.Em_Ferias(tcod:string;tdata:TDateTime):Boolean;
var
  adoferias :TAdoDAtaSet;
  str:string;
begin
result := false;
str := 'SELECT * FROM FERIAS WHERE COD = '''+tcod+''' AND '+
    '(month(GOZO_INI) = '+formatDateTime('mm',tdata)+') AND '+
     '(year(GOZO_INI) = '+formatDateTime('yyyy',tdata)+') ';
adoferias := AdoQuery(dircampotrabalho,str);
 with adoferias do
 begin
    if active = false then active :=true;
    if not eof then  result := true;
 end;
end;




function TAtualizaFolha.Gera_Tarefa:Boolean;
var
 i, j,ind_centro , ind_tab: integer;
 cod_ponto, campo :string;
// LOCAL  vet_Ndias := ||,
 fim_semana, inicio_semana : TDateTime;
 oPonto : TObjPOnto;
 tactive,  tindexName ,ttipo_mov: String;
 BMark : TBookMark;
 oTarefa : TObjTarefa;
 oRegistro : TObjRegistro;
 oCentro : TObjCentro;
 CodGleba : TCLTGleba;
 oCodigo  : TCLTCodigo;
 tvalor, thoras : double;
begin
{ttipo_mov := 'E';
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


function TAtualizaFolha.Preencha_Emp(oRegistro:TObjRegistro;oCentro:TObjCentro):string;
// Mexido p/ Novo Formato em 06.08.2000
var
tunid : string;
begin
result := '';
with oRegistro do
begin
  if Tipo <> 'R' then
  begin
  //  if (NUM_MOD = '') and (CODSER = '') then exit;
   if (CODSER = '') then exit;
    result := oservico.ServicoDesc(Codser);
    if oCentro.tot_quant <> 0 then
       result := result + trim(FloattoStrF(oCentro.tot_quant,ffnumber,8,2)) + ' '+ oservico.ServicoUNid(CodSer);
  end
  else
  if Tipo = 'R' then
  begin
    if ocentro.tot_diarias <> 0 then
       result := trim(FloattoStrF(oCentro.Tot_diarias,ffnumber,5,2)) + 'Jorns. ';
    if ocentro.tot_Horas <> 0 then
       result := result + trim(FloattoStrF(oCentro.Tot_Horas,ffnumber,5,2)) + ' H.Ext. ';
    if (CODSER <> '') then
        result := result + ' em '+oservico.ServicoDesc(Codser);

  end;
end;
end;


function TAtualizaFolha.CompacteCLTFOlha:boolean;
begin
{if Folhapack then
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


function PegValorDiariaAvulso(ttrab:string;tdata:TDateTime):double;

begin
  result := 0;
{  with dmTRab.tblCLTAVULSO do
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
  end;}
end;

// Calc_inss (funcoes)

function TAtualizaFolha.CalcSalbase(tcod:string;tsalbase:double;tadmi,tdata:TDateTime):double;
var
adocltreaj : TAdoDataSet;
str : string;
begin
 result := tsalbase;
 str := 'SELECT * FROM CLTREAJ WHERE TRAB = '''+tcod +'''';
 adocltreaj := AdoQuery(dircampotrabalho,str);
 with adocltreaj do
 begin
  if active = false then active :=true;
  while (not eof)  do
  begin
    if (not FieldbyName('REAJ').isnull) then
    begin
       if (FieldbyName('DATA').AsDatetime <= tdata) then
           result := ptRound(result * ( 1+(FieldbyName('REAJ').value/100 ) ),4);
    end;
    next;
  end;
 end;
 result := result * salmin;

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
{function CalcFgts(tdata:TDateTime) : double;  // VAlor_SAlMin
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



function TAtualizaFolha.TaxaInss(tdata:TDateTime;tvalor:double):double;
var
 tdataatual : TDateTime;
 tactive : boolean;
begin
 result := 0;
with adotabinss  do
begin
 if Active = false then  Active := true;
 first;
 while not eof and ( formatDateTime('yyyymm',FieldByName('DATA').asDateTime) > formatDateTime('yyyymm',tdata) ) do
    next;

  while ((not eof) and (result = 0) and (formatDateTime('yyyymm',tdata) >= formatDateTime('yyyymm',FieldbyName('DATA').asDateTime) ))
  do begin
     if (fieldbyName('VALOR1').asFLoat <= tvalor) and (fieldbyName('VALOR2').asFLoat >= tvalor) then
         result :=  fieldbyName('TAXA').asFLoat;
     next;
  end;
end;
end;

function VerifiqueAnosIndez(admi,opcao:tdatetime):integer;
var
aa,mm,dd : word;
aa1,mm1,dd1 : word;
begin
 result := 0;

 if (admi < strtodate('05/10/1988')) then
 begin
    if  (opcao = 0) then
        opcao := strtodate('05/10/1988')
    else
     if (opcao > strtodate('05/10/1988') ) then
        opcao := strtodate('05/10/1988');
 end;
 decodedate(admi,aa,mm,dd);

 decodedate(opcao,aa1,mm1,dd1);

 aa1 := (( aa1 - aa) * 12) + (mm1 - mm);

 if aa1 < 6 then exit;

 result :=  (aa1 div 12);
 if (aa1 mod 12) <= 6 then
 begin
    dd1 := dd1 - dd;
    if ((aa1 mod 12) = 6) and (dd1 > 0) then
        inc(result,1);
 end
 else
     inc(result,1);


end;


function TAtualizaFolha.Valor_DeduzIR(tdata:TDateTime) : double;
begin
 result := 0;
with adotabirdedu  do
begin
 if Active = false then  Active := true;
 first;
 while not eof and ( formatDateTime('yyyymm',FieldByName('DATA').asDateTime) > formatDateTime('yyyymm',tdata) ) do
    next;
 if eof then
    ShowMessage('Informe DEDUCAO IR '+datetostr(tdata))
 else
    result := FieldbyName('DEDUCAO').asFloat;
end;

//
end;

function TAtualizaFolha.PesqDeduzIR(tcod:string;tdata:TDateTime):double;
begin
//
result := Pesquise_IRDep(tcod,tdata);
if result <> 0 then
   result :=  ptRound(result * Valor_DeduzIR(tdata),2);

end;

function TAtualizaFolha.CalcIRF(tcod:string;tdata:TDateTime;tvalor,tinss:double):double;
var
// tdataatual : TDateTime;
 pesquise_depend : boolean;
 irded : double;
begin
 result := 0;
 tvalor := tvalor - tinss;
 pesquise_depend := false;
 IRded := 0;
with adotabirdedu  do
begin
 if Active = false then  Active := true;
 first;
 while not eof and ( formatDateTime('yyyymm',FieldByName('DATA').asDateTime) > formatDateTime('yyyymm',tdata) ) do
    next;
 if not eof then
 begin
//  tdataatual := FieldbyName('DATA').asDateTime;
  while ((not eof) and (result = 0) and (formatDateTime('yyyymm',tdata) >= formatDateTime('yyyymm',FieldbyName('DATA').asDateTime) ))
  do begin
     if (fieldbyName('BASE1').asFLoat <= tvalor) and (fieldbyName('BASE2').asFLoat >= tvalor) and
         (fieldbyName('ALIQ').asFLoat = 0) then
     begin
         result := -1;
         continue;
     end;
     if not pesquise_depend then
     begin
        irded := PesqDeduzIR(tcod,tdata);
        tvalor := tvalor - irded;
        pesquise_depend := true;
     end;
     if (fieldbyName('BASE1').asFLoat <= tvalor) and (fieldbyName('BASE2').asFLoat >= tvalor) then
     begin
         result :=  ((fieldbyName('ALIQ').asFLoat/100) *tvalor) - fieldbyName('DEDUZIR').asFLoat;
     end;

     next;
  end;
  if result =  -1 then result := 0;
 // active := tactive;
  if (result <> 0) and (formatDateTime('yyyymm',tdata) > '200203') then
  begin
    result := ptTruncRound(result,2);
  end;
 end;
 end;
end;

function TAtualizaFolha.CalcInss(tdata:TDateTime;tvalor:double):double;
var
// tdataatual : TDateTime;
// tactive : boolean;
 valormax,taxamax : double;
begin
 result := 0;
 with adotabinss  do
 begin
 if Active = false then  Active := true;
 first;
 while not eof and ( formatDateTime('yyyymm',FieldByName('DATA').asDateTime) > formatDateTime('yyyymm',tdata) ) do
    next;
 // encontrada a data de menor nivel possiciona no registro 1. dessa data
 // tdataatual := FieldbyName('DATA').asDateTime;
  valormax := 0;  taxamax:= 0;
  while ((not eof) and (result = 0) and (formatDateTime('yyyymm',tdata) >= formatDateTime('yyyymm',FieldbyName('DATA').asDateTime) ))
  do begin
     if (fieldbyName('VALOR1').asFLoat <= tvalor) and (fieldbyName('VALOR2').asFLoat >= tvalor) then
     begin
         result :=  ((fieldbyName('TAXA').asFLoat/100) *tvalor);

     end
     else
     begin
       valormax := fieldbyName('VALOR2').asFLoat;
       taxamax:= fieldbyName('TAXA').asFLoat;
     end;
     next;
  end;
  if (result = 0) and (tvalor > valormax) then
  begin
     result :=  ((taxamax/100) * valormax);
  end;
  // no INSS quando alcanÇar

  if (result <> 0) and (formatDateTime('yyyymm',tdata) > '200203') then
  begin
    result := ptTruncRound(result,2);
  end;
 end;
end;



function TAtualizaFolha.Calc_SalFAm(tdata:TDateTime;tvalor:double;depend:integer):double;
//var
//tdataatual : TDateTime;
begin
 result := 0;
 with adotabsalfam  do
 begin
 if Active = false then  Active := true;
 first;
 while not eof and ( formatDateTime('yyyymm',FieldByName('DATA').asDateTime) > formatDateTime('yyyymm',tdata) ) do
    next;

  while (not eof) and (result = 0) and (formatDateTime('yyyymm',tdata) >= formatDateTime('yyyymm',FieldbyName('DATA').asDateTime))  do
  begin
     if (fieldbyName('VALOR1').asFLoat <= tvalor) and (fieldbyName('VALOR2').asFLoat >= tvalor) then
         result :=  ptRound((fieldbyName('SALFAM').asFLoat * depend),2);
     next;
  end;
 end;
end;

{function MudeFormato_DOS_Windows:Boolean;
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


function FaltasInJustificadas(inicio,fim:TDateTime;ttrab:string):integer;
var
//oquery : TQuery;
ano,mes,dia : word;

indice_inicio, indice_fim : integer;
i, ind_mes , j: integer;
mmaainicio,mmaafim :string;
begin
{result := 0;
DecodeDate(inicio,ano,mes,dia);
indice_inicio := (dia * 2) - 1;
DecodeDate(FIM,ano,mes,dia);
indice_FIM := (dia * 2)-1 ;
mmaainicio:= formatDateTime('YYYYMM',inicio);
mmaafim := formatDateTime('YYYYMM',fim);
with dmTRab.tblCLTFolha do
begin
  if active = true then active := false;
  active := true;
  indexName := 'ICLOF2';
  IndexDefs.Update;
  setkey;
  fieldbyName('DATA').asDateTime := inicio;
  fieldbyName('TRAB').asString := ttrab;
  gotonearest;
  while not eof and (mmaafim >=
           formatDateTime('yyyymm',fieldbyName('DATA').asDateTime)) and
          (fieldbyName('TRAB').asString = ttrab)  do
  begin
    if ( FieldbyName('TIPO').isNull or  (FieldbyName('TIPO').asString <> 'D' ) or
        (FieldbyName('PONTO').asString = '' ) ) then
    begin
      next;
      continue;
    end;
     if (formatDateTime('YYYYMM',fieldbyName('DATA').asDatetime) = mmaainicio) then
      result := result + PegCodigoPOnto(indice_inicio,0,fieldbyName('PONTO').asstring,'FI')
   else if (formatDateTime('YYYYMM',fieldbyName('DATA').asDatetime) = mmaafim) then
       result := result + PegCodigoPOnto(0,indice_fim,fieldbyName('PONTO').asstring,'FI')
    else
      result := result + PegCodigoPOnto(0,0,fieldbyName('PONTO').asstring,'FI');
   next;
 end;
 active := false;
end;}
end;









function PegCodigoPOnto(i_Inicio,i_fim:integer;tponto,tcodigo:string):integer;
var
de,ate : integer;
begin
result := 0;
if trim(tponto) = '' then exit;
if i_inicio = 0 then
   de := 1
else
   de := i_inicio;
if i_fim = 0 then
   ate := length(tponto) - 1
else
   ate := i_fim;

while de < ate do
begin
  if (copy(tponto,de,2) = tcodigo) then
      inc(result,1);
  de := de + 2;
end;

end;

function DireitoFerias_Faltas(nfaltas:integer):integer;
begin
result := 30;
if nfaltas <= 5 then exit;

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

function DtaPagQuinzena(tdata:TdateTime):TdateTime;
var
tret : boolean;
nper : integer;
begin
  tret := false;
  nper := 0;
  while not tret do
  begin
     if DayofWeek(tdata-nper) = 6 then
     begin
        result := tdata-nper;
        tret := true;
     end
     else if DayofWeek(tdata+nper) = 6 then
     begin
        result := tdata+nper;
        tret := true;
     end;
     inc(nper,1);
  end;
end;


function TAtualizaFolha.CodificaDatas(tdata: TdateTime): boolean;
var
ano,mes,dia : word;
begin
DecodeDate(tdata,ano,mes,dia);
inicio := ENCodeDate(ano,mes,1);

fim := UltimoDiaMes(tdata);
DataDigitada := tdata;


end;

function TAtualizaFolha.TesteAdiantamento(inicio,fim: Tdate): boolean;
var
 adoadiantteste : TAdoDAtaSet;
 tlit,str : string;
begin

  tlit := '';
  result := true;
  str := 'select data, sum(adiant) totadiant from cltadian WHERE DATA BETWEEN '+
         ' CTOD('''+Formatdatetime('mm/dd/yyyy',inicio) +''') AND  '+
         'CTOD('''+Formatdatetime('mm/dd/yyyy',fim) +''') ';
 adoadiantteste := AdoQuery(dircampotrabalho,str);
 with adoadiantteste do
 begin
    if not active  then  active := true;
    first;
    while not eof do
    begin
       tlit := tlit+ ' Adiantamento já Lançado:'+ fieldbyname('data').AsString + ' R$'+floattostr(fieldbyname('totadiant').asfloat);
       next;
    end;
  end;
  if tlit <> '' then
  begin
    result := true;
     if MessageDlg(tlit+'. Refaz Lançamentos?',mtConfirmation,[mbOK,mbCancel],0) <> mrOk then
        result := false;
  end;

end;






end.





