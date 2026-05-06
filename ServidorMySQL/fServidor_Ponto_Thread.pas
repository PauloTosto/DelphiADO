unit fServidor_Ponto_Thread;

interface

uses Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, AdoInt, AdoDb, DB, DBXJSON, funcoes_uti_servidor, classes_uti, ExtCtrls,
  DateUtils, System.Contnrs,
  System.JSON, funcoes_trab_Servidor, ActiveX, Queries_Ponto;

type

  TobjMeses = Class(TObject)
    primeirodia, ultimodia: Tdate;
    anomes: string;
  End;

  TobjSalario = Class(TObject)
    salbase, diareal: double;
  End;

  TAdoObjects = Class(TObject)
    adofolhacalc: TadoDataSet;
  End;

  TPesquisaPonto_Server = class(TComponent)
  private
    FIncluiDemitidos: Boolean;
    FDoabort: Boolean;
    FDIRETORIO: string;
    oLista, ListaQuery, ListaRetorno: TList;

    function PegMeses(data1, data2: Tdate): TList;
    procedure SetDiretorio(const Value: string);

  public
    fimprocedimento: Boolean;
    AdoOrganizado: TadoDataSet;
    FArgs: TDBXCallback;
    FHoraInicio: TDateTime;
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    function ChameTodosProcedimentos(inicio, fim: TDateTime): Boolean;

    function SalariosAtividade_TThread(inicio, fim: TDateTime): TadoDataSet;

    function OrganizeAtividadeOriginal(adofolhacalc: TadoDataSet): TadoDataSet;

    function OrganizeAtividade(adofolhacalc: TadoDataSet): TadoDataSet;
    // published
    property IncluiDemitidos: Boolean read FIncluiDemitidos
      write FIncluiDemitidos;
    property diretorio: string read FDIRETORIO write SetDiretorio;

    property DoAbort: Boolean read FDoabort write FDoabort;

  end;

  TAsyncAtividade = class(TThread)
  private
    FIncluiDemitidos: Boolean;
    fsqlstr: string;
    FDIRETORIO: string;
    // FPATH_BASICO: string;
    // FUD_SERVER: string;
    FException: Exception;
    FInicio, FFim: Tdate;
    adofolhacapa, adofolhacalc, adoDataSet1: TadoDataSet;
    adoTabSal, adoCltReaj, AdoCltCad: TadoDataSet;
    // oPesquisaPonto: TPesquisaPonto_Server;
    ofolha: TAtualizaFolha;
    Valor_SalMin: double;
    procedure DoHandleException;
    procedure DoTerminate;
    procedure SetInicio(const Value: Tdate);
    procedure SetFim(const Value: Tdate);
    procedure SetDiretorio(const Value: string);
    procedure InicializeDadosTrabalhistas;
    procedure FecheTabelasAuxiliares;

    procedure PrepareDadosBrutos;
    procedure LeiaDados;
    procedure CalculeAtividade; // (adofolhacalc, adofolhacapa: TadoDataSet;

    function Domingo_HExtra(thoras, tsal: double): double;

    function Normal_HExtra(thoras, tsal: double): double;

    function Noturno_HExtra(thoras, tsal: double): double;

    function SalBaseCalc(ttrab: string; anomes: string): TobjSalario;



    // oLista: TList);

  public
    // OleVariant : oleVariant;
    fim_Thread: Boolean;

    procedure Execute; override;
    constructor Create(const CreateSuspended: Boolean; const Sqlstr: string;
      odiretorio: string; var oAdoFolhaCalc: TadoDataSet;
      Inclui_demitidos: Boolean; oinicio, oFim: Tdate);

    procedure HandleException; virtual;
    property inicio: Tdate read FInicio write SetInicio;
    property fim: Tdate read FFim write SetFim;
    property diretorio: string read FDIRETORIO write SetDiretorio;
    procedure OnTerminate(Sender: TObject);

  end;

implementation

// uses u_dmadofinan;

{ TPesquisaPonto_Server }

function NovaAdoQueryLocal(adodataset: TadoDataSet; diretorio: String;
  strselect: string): TadoDataSet;
var
  ConnStr: WideString;
begin
  result := adodataset; // adodataset;
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  result.ConnectionString := ConnStr;
  result.CommandType := CmdText;
  result.CommandText := strselect;
  result.CursorLocation := clUseClient;
  result.Active := true;
  // result.First;
end;

function TPesquisaPonto_Server.ChameTodosProcedimentos(inicio,
  fim: TDateTime): Boolean;
begin
  fimprocedimento := false;
  AdoOrganizado := nil;
  try

    AdoOrganizado := SalariosAtividade_TThread(inicio, fim);
    if DoAbort = false then
      AdoOrganizado := OrganizeAtividadeOriginal(AdoOrganizado)
    else
      AdoOrganizado := nil;
  finally
    fimprocedimento := true;
  end;

end;

constructor TPesquisaPonto_Server.Create(AOwner: TComponent);
begin
  inherited;
end;

destructor TPesquisaPonto_Server.Destroy;
begin
  inherited;
end;

function TPesquisaPonto_Server.PegMeses(data1, data2: Tdate): TList;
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

function TPesquisaPonto_Server.OrganizeAtividade(adofolhacalc: TadoDataSet)
  : TadoDataSet;
var
  AdoOrganizado: TadoDataSet;
  efetivas: double;
  ok, tnum_mod, tcodser, tsetor, tgleba, tquadra: string;
  vdiarias, vhoras50, vhorasfe, vdias_adc, vhoras100: double;
  ultimadata, inicio, fim: TDateTime;
  condicaodata: Boolean;
  ID_OUTRO: Integer;
begin
  AdoOrganizado := TadoDataSet.Create(nil);
  AdoOrganizado.Clone(adofolhacalc);
  AdoOrganizado.Recordset := nil;
  with AdoOrganizado.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;

  AdoOrganizado.CreateDataSet;

  adofolhacalc.SORT := 'NUM_MOD,CODSER,SETOR,GLEBA,QUADRA,INICIO';
  adofolhacalc.First;
  ID_OUTRO := 0;
  while (not adofolhacalc.eof) do
  begin
    tnum_mod := adofolhacalc.FieldByName('NUM_MOD').AsString;
    tcodser := adofolhacalc.FieldByName('CODSER').AsString;
    tsetor := adofolhacalc.FieldByName('SETOR').AsString;
    tgleba := adofolhacalc.FieldByName('GLEBA').AsString;
    tquadra := adofolhacalc.FieldByName('QUADRA').AsString;
    vdiarias := 0;
    efetivas := 0;
    vhoras50 := 0;
    vhoras100 := 0;
    vhorasfe := 0;
    vdias_adc := 0;
    // ultimadata := adoFolhaCalc.FieldByName('FIM').asDateTime;
    condicaodata := true;
    inicio := adofolhacalc.FieldByName('INICIO').asDateTime;
    // ultimadata := inicio;
    fim := adofolhacalc.FieldByName('fim').asDateTime;
    ok := adofolhacalc.FieldByName('OK').AsString;
    INC(ID_OUTRO, 1);
    while ((tnum_mod + tcodser + tsetor + tgleba + tquadra)
      = (adofolhacalc.FieldByName('NUM_MOD').AsString + adofolhacalc.FieldByName
      ('CODSER').AsString + adofolhacalc.FieldByName('SETOR').AsString +
      adofolhacalc.FieldByName('GLEBA').AsString + adofolhacalc.FieldByName
      ('QUADRA').AsString)) and (not adofolhacalc.eof) do
    begin
      if ((adofolhacalc.FieldByName('INICIO').asDateTime - fim) > 6) then
      begin
        break;
      end;
      if (adofolhacalc.FieldByName('SALARIO').AsFloat = 0) and
        (adofolhacalc.FieldByName('HORASEXTRA').AsFloat = 0) and
        (adofolhacalc.FieldByName('VDIAS_ADC').AsFloat = 0) then
      begin
        adofolhacalc.Next;
        continue;
      end;
      efetivas := efetivas + adofolhacalc.FieldByName('EFETIVAS').AsFloat;
      vdiarias := vdiarias + adofolhacalc.FieldByName('VDIARIAS').AsFloat;
      vhoras50 := vhoras50 + adofolhacalc.FieldByName('VHORAS50').AsFloat;
      vhoras100 := vhoras100 + adofolhacalc.FieldByName('VHORAS100N').AsFloat;
      vhorasfe := vhorasfe + adofolhacalc.FieldByName('VHORASFE').AsFloat;
      vdias_adc := vdias_adc + adofolhacalc.FieldByName('VDIAS_ADC').AsFloat;
      ok := adofolhacalc.FieldByName('OK').AsString;
      if (fim < adofolhacalc.FieldByName('FIM').asDateTime) then
        fim := adofolhacalc.FieldByName('FIM').asDateTime;
      adofolhacalc.Edit;
      adofolhacalc.FieldByName('ID_OUTRO').AsInteger := ID_OUTRO;
      adofolhacalc.Post;

      adofolhacalc.Next;

    end;
    AdoOrganizado.Insert;
    AdoOrganizado.FieldByName('ID').AsInteger := ID_OUTRO;
    AdoOrganizado.FieldByName('SETOR').AsString := tsetor;
    AdoOrganizado.FieldByName('GLEBA').AsString := tgleba;
    AdoOrganizado.FieldByName('QUADRA').AsString := tquadra;
    AdoOrganizado.FieldByName('NUM_MOD').AsString := tnum_mod;
    AdoOrganizado.FieldByName('CODSER').AsString := tcodser;
    AdoOrganizado.FieldByName('INICIO').asDateTime := inicio;
    AdoOrganizado.FieldByName('FIM').asDateTime := fim;
    AdoOrganizado.FieldByName('OK').AsString := ok;
    AdoOrganizado.FieldByName('VDIARIAS').AsFloat := vdiarias;
    AdoOrganizado.FieldByName('EFETIVAS').AsFloat := efetivas;
    AdoOrganizado.FieldByName('VHORAS50').AsFloat := vhoras50;
    AdoOrganizado.FieldByName('VHORASFE').AsFloat := vhorasfe;

    AdoOrganizado.FieldByName('VDIAS_ADC').AsFloat := vdias_adc;
    AdoOrganizado.FieldByName('VHORAS100N').AsFloat := vhoras100;
    AdoOrganizado.FieldByName('SALARIO').AsFloat := vdiarias;
    AdoOrganizado.FieldByName('HORASEXTRA').AsFloat := vhoras50 + vhorasfe +
      vhoras100;
    AdoOrganizado.FieldByName('SALBRUTO').AsFloat := vdiarias +
      AdoOrganizado.FieldByName('HORASEXTRA').AsFloat + vdias_adc;

    AdoOrganizado.Post;
  end;
  result := AdoOrganizado;
end;

function TPesquisaPonto_Server.OrganizeAtividadeOriginal
  (adofolhacalc: TadoDataSet): TadoDataSet;
var
  AdoOrganizado: TadoDataSet;
  efetivas: double;
  ok, tnum_mod, tcodser, tsetor, tgleba, tquadra: string;
  vdiarias, vhoras50, vhorasfe, vdias_adc, vhoras100: double;
  ultimadata, inicio, fim: TDateTime;
  condicaodata: Boolean;
  ClientInstruction: TJsonObject;
begin
  AdoOrganizado := TadoDataSet.Create(nil);
  AdoOrganizado.Clone(adofolhacalc);
  AdoOrganizado.Recordset := nil;

  AdoOrganizado.CreateDataSet;

  adofolhacalc.SORT := 'NUM_MOD,CODSER,SETOR,GLEBA,QUADRA,INICIO';
  adofolhacalc.First;

  if (FArgs <> nil) then
  begin

    ClientInstruction :=
      FArgs.Execute(TJSONString.Create(inttostr(SecondsBetween(Now, FHoraInicio)
      ) + ':' + 'Organizando as Datas')) as TJsonObject;
    if ClientInstruction.Get(0).JsonString.Value = 'Abort' then
    begin
      if ClientInstruction.Get(0).JsonValue.ToString = 'true' then
      begin
        DoAbort := true;
        FreeAndNil(ClientInstruction);
        exit;
      end;
    end
    else
      FreeAndNil(ClientInstruction);

  end;

  while (not adofolhacalc.eof) do
  begin
    tnum_mod := adofolhacalc.FieldByName('NUM_MOD').AsString;
    tcodser := adofolhacalc.FieldByName('CODSER').AsString;
    tsetor := adofolhacalc.FieldByName('SETOR').AsString;
    tgleba := adofolhacalc.FieldByName('GLEBA').AsString;
    tquadra := adofolhacalc.FieldByName('QUADRA').AsString;
    vdiarias := 0;
    efetivas := 0;
    vhoras50 := 0;
    vhoras100 := 0;
    vhorasfe := 0;
    vdias_adc := 0;
    // ultimadata := adoFolhaCalc.FieldByName('FIM').asDateTime;
    condicaodata := true;
    inicio := adofolhacalc.FieldByName('INICIO').asDateTime;
    // ultimadata := inicio;
    fim := adofolhacalc.FieldByName('fim').asDateTime;
    ok := adofolhacalc.FieldByName('OK').AsString;
    while ((tnum_mod + tcodser + tsetor + tgleba + tquadra)
      = (adofolhacalc.FieldByName('NUM_MOD').AsString + adofolhacalc.FieldByName
      ('CODSER').AsString + adofolhacalc.FieldByName('SETOR').AsString +
      adofolhacalc.FieldByName('GLEBA').AsString + adofolhacalc.FieldByName
      ('QUADRA').AsString)) and (not adofolhacalc.eof) do
    begin

      if ((adofolhacalc.FieldByName('INICIO').asDateTime - fim) > 6) then
      begin
        break;
      end;
      if (adofolhacalc.FieldByName('SALARIO').AsFloat = 0) and
        (adofolhacalc.FieldByName('HORASEXTRA').AsFloat = 0) and
        (adofolhacalc.FieldByName('VDIAS_ADC').AsFloat = 0) then
      begin
        adofolhacalc.Next;
        continue;
      end;
      efetivas := efetivas + adofolhacalc.FieldByName('EFETIVAS').AsFloat;
      vdiarias := vdiarias + adofolhacalc.FieldByName('VDIARIAS').AsFloat;
      vhoras50 := vhoras50 + adofolhacalc.FieldByName('VHORAS50').AsFloat;
      vhoras100 := vhoras100 + adofolhacalc.FieldByName('VHORAS100N').AsFloat;
      vhorasfe := vhorasfe + adofolhacalc.FieldByName('VHORASFE').AsFloat;
      vdias_adc := vdias_adc + adofolhacalc.FieldByName('VDIAS_ADC').AsFloat;
      ok := adofolhacalc.FieldByName('OK').AsString;
      if (fim < adofolhacalc.FieldByName('FIM').asDateTime) then
        fim := adofolhacalc.FieldByName('FIM').asDateTime;
      adofolhacalc.Next;

    end;
    AdoOrganizado.Insert;
    AdoOrganizado.FieldByName('SETOR').AsString := tsetor;
    AdoOrganizado.FieldByName('GLEBA').AsString := tgleba;
    AdoOrganizado.FieldByName('QUADRA').AsString := tquadra;
    AdoOrganizado.FieldByName('NUM_MOD').AsString := tnum_mod;
    AdoOrganizado.FieldByName('CODSER').AsString := tcodser;
    AdoOrganizado.FieldByName('INICIO').asDateTime := inicio;
    AdoOrganizado.FieldByName('FIM').asDateTime := fim;
    AdoOrganizado.FieldByName('OK').AsString := ok;
    AdoOrganizado.FieldByName('VDIARIAS').AsFloat := vdiarias;
    AdoOrganizado.FieldByName('EFETIVAS').AsFloat := efetivas;
    AdoOrganizado.FieldByName('VHORAS50').AsFloat := vhoras50;
    AdoOrganizado.FieldByName('VHORASFE').AsFloat := vhorasfe;

    AdoOrganizado.FieldByName('VDIAS_ADC').AsFloat := vdias_adc;
    AdoOrganizado.FieldByName('VHORAS100N').AsFloat := vhoras100;
    AdoOrganizado.FieldByName('SALARIO').AsFloat := vdiarias;
    AdoOrganizado.FieldByName('HORASEXTRA').AsFloat := vhoras50 + vhorasfe +
      vhoras100;
    AdoOrganizado.FieldByName('SALBRUTO').AsFloat := vdiarias +
      AdoOrganizado.FieldByName('HORASEXTRA').AsFloat + vdias_adc;

    AdoOrganizado.Post;

  end;
  result := AdoOrganizado;
  if (FArgs <> nil) then
  begin
    ClientInstruction :=
      FArgs.Execute(TJSONString.Create(inttostr(SecondsBetween(Now, FHoraInicio)
      ) + ':' + 'Fim de Organizando as Datas')) as TJsonObject;
    if ClientInstruction.Get(0).JsonString.Value = 'Abort' then
    begin
      if ClientInstruction.Get(0).JsonValue.ToString = 'true' then
      begin
        DoAbort := true;
        FreeAndNil(ClientInstruction);
        exit;
      end;
    end
    else
      FreeAndNil(ClientInstruction);

  end;

end;

function TPesquisaPonto_Server.SalariosAtividade_TThread(inicio, fim: TDateTime)
  : TadoDataSet;
var
  ListaStr: TStrings;
  i, j: Integer;
  oAdoRetorno: TAdoObjects;
  oThread: array of TAsyncAtividade;
  fim_loop: Boolean;
  adofolhacalcgeral, adofolhacapageral: TadoDataSet;
  ClientInstruction: TJsonObject;
begin
  oLista := PegMeses(inicio, fim);
  ListaStr := TStringList.Create;
  ListaQuery := TList.Create;

  if (FArgs <> nil) then
  begin

    ClientInstruction :=
      FArgs.Execute(TJSONString.Create(inttostr(SecondsBetween(Now, FHoraInicio)
      ) + ':' + 'Pesquisando CltPonto.DBF')) as TJsonObject;
    if ClientInstruction.Get(0).JsonString.Value = 'Abort' then
    begin
      if ClientInstruction.Get(0).JsonValue.ToString = 'true' then
      begin
        DoAbort := true;
        FreeAndNil(ClientInstruction);
        exit;
      end;
    end
    else
      FreeAndNil(ClientInstruction);

  end;

  try
    for i := 0 to oLista.Count - 1 do
    begin
      ListaStr.Add(StrPegPontoAtividades(TobjMeses(oLista[i]).primeirodia,
        TobjMeses(oLista[i]).ultimodia));
      oAdoRetorno := TAdoObjects.Create;
      oAdoRetorno.adofolhacalc := TadoDataSet.Create(nil);
      ListaQuery.Add(oAdoRetorno);

    end;
  except
    exit;
  end;

  if ListaQuery.Count = 0 then
    exit;

  SetLength(oThread, oLista.Count);
  for i := 0 to oLista.Count - 1 do
  begin
    oThread[i] := TAsyncAtividade.Create(true, ListaStr[i], diretorio,
      TAdoObjects(ListaQuery[i]).adofolhacalc, FIncluiDemitidos,
      TobjMeses(oLista[i]).primeirodia, TobjMeses(oLista[i]).ultimodia);
  end;
  for i := Low(oThread) to High(oThread) do
  begin
    oThread[i].Start;
  end;
  fim_loop := false;
  while fim_loop = false do
  begin
    fim_loop := true;

    for i := Low(oThread) to High(oThread) do
    begin
      fim_loop := fim_loop and oThread[i].fim_Thread;
    end;
    if fim_loop = true then
      continue;

    if DoAbort then
    begin
      for i := Low(oThread) to High(oThread) do
      begin
        if assigned(oThread[i]) and (oThread[i].fim_Thread = false) then
        begin
          oThread[i].Terminate;
          oThread[i].WaitFor;
          // oThread[i].Free;
        end;
      end;
    end;
    Application.ProcessMessages;
  end;

  if (FArgs <> nil) then
  begin
    ClientInstruction := FArgs.Execute(TJSONString.Create(inttostr(SecondsBetween(Now, FHoraInicio)
      ) + ':' + 'Fim Pesquisa CltPonto')) as TJsonObject;
    if ClientInstruction.Get(0).JsonString.Value = 'Abort' then
    begin
      if ClientInstruction.Get(0).JsonValue.ToString = 'true' then
      begin
        DoAbort := true;
        FreeAndNil(ClientInstruction);

      end;
    end
    else
      FreeAndNil(ClientInstruction);
  end;

  if DoAbort then
  begin
    if (FArgs <> nil) then
    begin
      ClientInstruction :=
        FArgs.Execute(TJSONString.Create(inttostr(SecondsBetween(Now,
        FHoraInicio)) + 'Abortado')) as TJsonObject;
      FreeAndNil(ClientInstruction);

    end;

    TadoDataSet.Create(nil);
    exit;
  end;

  adofolhacalcgeral := TadoDataSet.Create(nil);
  adofolhacalcgeral.Clone(TAdoObjects(ListaQuery[0]).adofolhacalc);

  if (FArgs <> nil) then
  begin
    ClientInstruction :=
      FArgs.Execute(TJSONString.Create(inttostr(SecondsBetween(Now, FHoraInicio)
      ) + ':' + 'Descarregando Pesquisa CltPonto')) as TJsonObject;
    if ClientInstruction.Get(0).JsonString.Value = 'Abort' then
    begin
      if ClientInstruction.Get(0).JsonValue.ToString = 'true' then
      begin
        DoAbort := true;
        FreeAndNil(ClientInstruction);

      end;
    end
    else
      FreeAndNil(ClientInstruction);
  end;

  for i := 1 to ListaQuery.Count - 1 do
  begin
    with TAdoObjects(ListaQuery[i]) do
    begin
      adofolhacalc.First;
      while not adofolhacalc.eof do
      begin
        adofolhacalcgeral.Insert;
        adofolhacalcgeral.CopyFields(adofolhacalc);
        { for j := 0 to adofolhacalc.Fields.Count - 1 do
          begin
          if (adofolhacalcgeral.FieldDefs.indexof(adofolhacalc.Fields[j]
          .DisplayName) < 0) then
          continue;
          adofolhacalcgeral.FieldByName(adofolhacalc.Fields[j].DisplayName)
          .Value := adofolhacalc.FieldByName
          (adofolhacalc.Fields[j].DisplayName).Value;
          end; }
        adofolhacalcgeral.Post;
        adofolhacalc.Next;
      end;
    end;
  end;

  if (FArgs <> nil) then
  begin
    ClientInstruction :=
      FArgs.Execute(TJSONString.Create(inttostr(SecondsBetween(Now, FHoraInicio)
      ) + ':' + 'Fim Descarga ')) as TJsonObject;
    if ClientInstruction.Get(0).JsonString.Value = 'Abort' then
    begin
      if ClientInstruction.Get(0).JsonValue.ToString = 'true' then
      begin
        DoAbort := true;
        FreeAndNil(ClientInstruction);

      end;
    end
    else
      FreeAndNil(ClientInstruction);
  end;

  result := adofolhacalcgeral;

end;

procedure TPesquisaPonto_Server.SetDiretorio(const Value: string);
begin
  FDIRETORIO := Value;
end;

{ TAsyncAtividade }

procedure TAsyncAtividade.CalculeAtividade;
var
  objSalario: TobjSalario;
  efetivas, adcs, diarias, horasfe, horas50: double;
  vadcs, vdiarias, vhorasfe, vhoras50, vadcNoturno: double;
  vadcs_r, vdiarias_r, vhorasfe_r, vhoras50_r, vadcNoturno_r: double;
  noturno: string;
  ttrab: string; // , anomes
  i: Integer;
  bmark, bmarkmaior: TBytes;
  nometrabalhador, str: string;

begin

  adofolhacapa.SORT := 'TRAB';
  adofolhacapa.First;
  ttrab := '';

  while (not adofolhacapa.eof) and not(terminated) do
  begin

    adofolhacalc.Filtered := false;
    adofolhacalc.Filter := '(TRAB = ' +
      QuotedStr(adofolhacapa.FieldByName('TRAB').AsString) + ') and ' +
      ' (ANOMES = ' + QuotedStr(adofolhacapa.FieldByName('ANOMES').AsString) +
      ') '; // + ' AND (NOTURNO  = NULL)';
    adofolhacalc.Filtered := true;
    adofolhacalc.First;
    // caso dos demitidos
    AdoCltCad.Filter := 'CODCAD = ' + QuotedStr(adofolhacapa.FieldByName('TRAB')
      .AsString);
    AdoCltCad.Filtered := true;

    if ((FIncluiDemitidos = false) and (AdoCltCad.FieldByName('DEMI').asDateTime
      <> DAtaVazia) and (formatDateTime('yyyymm', AdoCltCad.FieldByName('DEMI')
      .asDateTime) <= adofolhacalc.FieldByName('ANOMES').AsString)) then
    begin
      while not adofolhacalc.eof do
      begin
        adofolhacalc.delete;
      end;
      adofolhacapa.Next;
      continue;
    end;
    objSalario := SalBaseCalc(adofolhacalc.FieldByName('TRAB').AsString,
      adofolhacalc.FieldByName('ANOMES').AsString);
    ttrab := adofolhacalc.FieldByName('TRAB').AsString;
    // pega os valores da "capa" do trabalhador e calcula (depois delete esse registro)
    // nometrabalhador :=  adocltCad.FieldByName('NOMECAD').AsString;                 //CLTCadNome(ttrab);
    adcs := adofolhacapa.FieldByName('DIAS_ADC').AsFloat;
    diarias := adofolhacapa.FieldByName('DIARIAS').AsFloat;
    horasfe := adofolhacapa.FieldByName('HORASFE').AsFloat;
    horas50 := adofolhacapa.FieldByName('HORAS50').AsFloat;
    efetivas := adofolhacapa.FieldByName('EFETIVAS').AsFloat;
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

    if (adofolhacalc.FieldByName('NOTURNO').AsString = 'X') then
    begin
      vadcNoturno := ptRound(((vdiarias + vhorasfe + vhoras50) * 0.25), 2);

    end;
    vadcNoturno_r := vadcNoturno;
    vadcs_r := vadcs;
    vdiarias_r := vdiarias;
    vhorasfe_r := vhorasfe;
    vhoras50_r := vhoras50;

    while (not adofolhacalc.eof) and (not terminated) do
    begin
      adofolhacalc.Edit;
      // adofolhacalc.FieldByName('NOME').AsString := nometrabalhador;
      adofolhacalc.FieldByName('DIAREAL').AsFloat := objSalario.diareal;
      adofolhacalc.FieldByName('DIAS').AsFloat :=
        ptRound((adofolhacalc.FieldByName('DIARIAS').AsFloat / 8), 3);
      if adofolhacalc.FieldByName('DIARIAS').AsFloat <> 0 then
      begin
        adofolhacalc.FieldByName('VDIARIAS').AsFloat :=
          ptRound((adofolhacalc.FieldByName('DIARIAS').AsFloat / diarias) *
          vdiarias, 2);
        vdiarias_r := vdiarias_r - adofolhacalc.FieldByName('VDIARIAS').AsFloat;
      end;
      if (adofolhacalc.FieldByName('DIAS_ADC').AsFloat <> 0) then
      begin
        adofolhacalc.FieldByName('VDIAS_ADC').AsFloat :=
          ptRound((adofolhacalc.FieldByName('DIAS_ADC').AsFloat / adcs) *
          vadcs, 2);
        vadcs_r := vadcs_r - adofolhacalc.FieldByName('VDIAS_ADC').AsFloat;
      end;
      if (adofolhacalc.FieldByName('HORASFE').AsFloat <> 0) and (horasfe <> 0)
      then
      begin
        adofolhacalc.FieldByName('VHORASFE').AsFloat :=
          ptRound((adofolhacalc.FieldByName('HORASFE').AsFloat / horasfe) *
          vhorasfe, 2);
        vhorasfe_r := vhorasfe_r - adofolhacalc.FieldByName('VHORASFE').AsFloat;
      end;
      if (adofolhacalc.FieldByName('HORAS50').AsFloat <> 0) and (horas50 <> 0)
      then
      begin
        adofolhacalc.FieldByName('VHORAS50').AsFloat :=
          ptRound((adofolhacalc.FieldByName('HORAS50').AsFloat / horas50) *
          vhoras50, 2);
        vhoras50_r := vhoras50_r - adofolhacalc.FieldByName('VHORAS50').AsFloat;
      end;
      if (vadcNoturno <> 0) then
      begin
        adofolhacalc.FieldByName('VHORAS100N').AsFloat :=
          ptRound(((adofolhacalc.FieldByName('VDIARIAS').AsFloat +
          adofolhacalc.FieldByName('VHORASFE').AsFloat +
          adofolhacalc.FieldByName('VHORAS50').AsFloat) * 0.25), 2);
        vadcNoturno_r := vadcNoturno_r - adofolhacalc.FieldByName
          ('VHORAS100N').AsFloat;
      end;

      adofolhacalc.FieldByName('SALARIO').AsFloat :=
        adofolhacalc.FieldByName('VDIARIAS').AsFloat;
      adofolhacalc.FieldByName('HORASEXTRA').AsFloat :=
        adofolhacalc.FieldByName('VHORASFE').AsFloat + adofolhacalc.FieldByName
        ('VHORAS50').AsFloat;

      if (vadcNoturno <> 0) then
      begin
        adofolhacalc.FieldByName('HORASEXTRA').AsFloat :=
          adofolhacalc.FieldByName('HORASEXTRA').AsFloat +
          adofolhacalc.FieldByName('VHORAS100N').AsFloat;
      end;

      adofolhacalc.Post;
      adofolhacalc.Next;
    end;
    if (vdiarias_r <> 0) then
    begin
      adofolhacalc.SORT := 'VDIARIAS DESC';
      adofolhacalc.First;
      adofolhacalc.Edit;
      adofolhacalc.FieldByName('VDIARIAS').AsFloat :=
        adofolhacalc.FieldByName('VDIARIAS').AsFloat + vdiarias_r;
      adofolhacalc.FieldByName('SALARIO').AsFloat :=
        adofolhacalc.FieldByName('SALARIO').AsFloat + vdiarias_r;

      adofolhacalc.Post;
    end;
    if (vhoras50_r <> 0) then
    begin
      adofolhacalc.SORT := 'VHORAS50 DESC';
      adofolhacalc.First;
      adofolhacalc.Edit;
      adofolhacalc.FieldByName('VHORAS50').AsFloat :=
        adofolhacalc.FieldByName('VHORAS50').AsFloat + vhoras50_r;
      adofolhacalc.FieldByName('HORASEXTRA').AsFloat :=
        adofolhacalc.FieldByName('HORASEXTRA').AsFloat + vhoras50_r;

      adofolhacalc.Post;
    end;
    if (vhorasfe_r <> 0) then
    begin
      adofolhacalc.SORT := 'VHORASFE DESC';
      adofolhacalc.First;
      adofolhacalc.Edit;
      adofolhacalc.FieldByName('VHORASFE').AsFloat :=
        adofolhacalc.FieldByName('VHORASFE').AsFloat + vhorasfe_r;
      adofolhacalc.FieldByName('HORASEXTRA').AsFloat :=
        adofolhacalc.FieldByName('HORASEXTRA').AsFloat + vhorasfe_r;

      adofolhacalc.Post;
    end;
    if (vadcs_r <> 0) then
    begin
      adofolhacalc.SORT := 'VDIAS_ADC DESC';
      adofolhacalc.First;
      adofolhacalc.Edit;
      adofolhacalc.FieldByName('VDIAS_ADC').AsFloat :=
        adofolhacalc.FieldByName('VDIAS_ADC').AsFloat + vadcs_r;
      adofolhacalc.Post;
    end;
    if (vadcNoturno_r <> 0) then
    begin
      adofolhacalc.SORT := 'VHORAS100N DESC';
      adofolhacalc.First;
      adofolhacalc.Edit;
      adofolhacalc.FieldByName('VHORAS100N').AsFloat :=
        adofolhacalc.FieldByName('VHORAS100N').AsFloat + vadcNoturno_r;
      adofolhacalc.FieldByName('HORASEXTRA').AsFloat :=
        adofolhacalc.FieldByName('HORASEXTRA').AsFloat + vadcNoturno_r;

      adofolhacalc.Post;
    end;

    adofolhacalc.SORT := '';
    adofolhacapa.Next;
  end;

  adofolhacalc.Filtered := false;

end;

constructor TAsyncAtividade.Create(const CreateSuspended: Boolean;
  const Sqlstr: string; odiretorio: String; var oAdoFolhaCalc: TadoDataSet;
  Inclui_demitidos: Boolean; oinicio, oFim: Tdate);

begin

  fsqlstr := Sqlstr;
  FDIRETORIO := odiretorio;
  // FPATH_BASICO := PATH_BASICO;
  // FUD_SERVER := UD_SERVER;
  // FreeOnTerminate := true;

  adofolhacalc := oAdoFolhaCalc;
  adofolhacapa := TadoDataSet.Create(nil);
  // SqlConnection1 := oSqlConnection;
  // Foarray := TJsonArray.create;
  // := false;

  FIncluiDemitidos := Inclui_demitidos;

  FInicio := oinicio;
  FFim := oFim;

  inherited Create(CreateSuspended);

end;

procedure TAsyncAtividade.DoHandleException;
begin
  // Cancel the mouse capture
  fim_Thread := true;
  // ShowMessage('Acabei Thread');
  if GetCapture <> 0 then
    SendMessage(GetCapture, WM_CANCELMODE, 0, 0);
  // Now actually show the exception
  if FException is Exception then
    Application.ShowException(FException)
  else
    ShowException(FException, nil);

end;

procedure TAsyncAtividade.DoTerminate;
begin
  fim_Thread := true;
  // ShowMessage('Acabei Thread');
end;

procedure TAsyncAtividade.Execute;
begin
  FException := nil;
  CoInitialize(nil);
  try
    try
      fim_Thread := false;
      try

        try
          LeiaDados;

        except
          ShowMessage('Leitura ');
          HandleException;
        end;
        if not terminated then
        begin
          try
            PrepareDadosBrutos;
          finally
            if (adoDataSet1 <> nil) then
            begin
              adoDataSet1.Active := false;
              adoDataSet1.Destroy;
            end;
          end;
        end
        else
          fim_Thread := true;
        if not terminated then
        begin

          try
            InicializeDadosTrabalhistas;
          except
            ShowMessage('Leitura 2');
            HandleException;
          end;

          try
            CalculeAtividade;
          finally
            FecheTabelasAuxiliares;
          end;
        end;

      finally
        fim_Thread := true;
      end;

    except
      HandleException;
    end;
  finally
    fim_Thread := true;

    CoUnInitialize();
  end;

end;

procedure TAsyncAtividade.FecheTabelasAuxiliares;
begin
  if (adoCltReaj <> nil) then
  begin
    if adoCltReaj.Active then
      adoCltReaj.Active := false;
    adoCltReaj.Destroy;
  end;
  if (AdoCltCad <> nil) then
  begin
    if AdoCltCad.Active then
      AdoCltCad.Active := false;
    AdoCltCad.Destroy;
  end;

end;

procedure TAsyncAtividade.HandleException;
begin
  // This function is virtual so you can override it
  // and add your own functionality.
  FException := Exception(ExceptObject);
  try
    // Don't show EAbort messages
    if not(FException is EAbort) then
      Synchronize(DoHandleException);
  finally
    FException := nil;
  end;

end;

procedure TAsyncAtividade.InicializeDadosTrabalhistas;
var
  diretorio, str: string;
begin
  // diretorio := FUD_SERVER + FPATH_BASICO;
  adoTabSal := TadoDataSet.Create(nil);
  adoTabSal := NovaAdoQueryLocal(adoTabSal, FDIRETORIO,
    'SELECT  data, valor, fgts FROM TABSAL WHERE (valor <> 0) ORDER BY DATA DESC');

  Valor_SalMin := 0;
  with adoTabSal do
  begin
    // if Active = false then
    // Active := true;
    First;
    while not eof and (formatDateTime('yyyymm', FieldByName('DATA').asDateTime)
      > formatDateTime('yyyymm', fim)) do
      Next;

    if eof then
      Valor_SalMin := 0 // ShowMessage('Informe Sal Minimo')
    else
      Valor_SalMin := FieldByName('VALOR').AsFloat;
  end;

  if (adoTabSal <> nil) then
  begin
    if adoTabSal.Active then
      adoTabSal.Active := false;
    adoTabSal.Destroy;
  end;

  try
    adoCltReaj := TadoDataSet.Create(nil);
    str := 'SELECT  CLTREAJ.*, cltcad.ult_atual, cltcad.salbase ' +
      ' FROM         REAJUSTE as CLTREAJ, cltcad ' +
      ' WHERE        CLTREAJ.trab = cltcad.codcad AND (CLTREAJ.trab <> '''') AND '
      + ' (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
      + '  (substr(dtos(cltcad.demi), 1, 6) => ''' + formatDateTime('yyyymm',
      inicio) + ''')) and ' + ' (CLTREAJ.data <=  CTOD(''' +
      formatDateTime('mm/dd/yyyy', fim) + ''')) ' +
      ' ORDER BY CLTREAJ.trab, CLTREAJ.data ';
    adoCltReaj := NovaAdoQueryLocal(adoCltReaj, FDIRETORIO, str);

  except
    adoCltReaj := TadoDataSet.Create(nil);
    str := 'SELECT  CLTREAJ.TRAB,CLTREAJ.DATA,CLTREAJ.REAJ as REAJ_CALC,0 as MIN_CALC,0 as RESIDUO,0 AS PERCCONF, cltcad.ult_atual, cltcad.salbase '
      + ' FROM         CLTREAJ, cltcad ' +
      ' WHERE        CLTREAJ.trab = cltcad.codcad AND (CLTREAJ.trab <> '''') AND '
      + ' (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
      + '  (substr(dtos(cltcad.demi), 1, 6) => ''' + formatDateTime('yyyymm',
      inicio) + ''')) and ' + ' (CLTREAJ.data <=  CTOD(''' +
      formatDateTime('mm/dd/yyyy', fim) + ''')) ' +
      ' ORDER BY CLTREAJ.trab, CLTREAJ.data ';
    adoCltReaj := NovaAdoQueryLocal(adoCltReaj, FDIRETORIO, str);

  end;
  AdoCltCad := TadoDataSet.Create(nil);
  str := 'SELECT codcad,SALBASE,ADMI,DEMI FROM CLTCAD ' +
    ' WHERE    (CODCAD <> '''') AND ' +
    ' (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
    + '  (substr(dtos(cltcad.demi), 1, 6) => ''' + formatDateTime('yyyymm',
    inicio) + ''') ) ';
  AdoCltCad := NovaAdoQueryLocal(AdoCltCad, FDIRETORIO, str);

end;

procedure TAsyncAtividade.LeiaDados;
var
  ConnStr: WideString;
  // ojson: ClassAdoParse;
  diretorio: string;
begin
  // diretorio := FUD_SERVER + FPATH_BASICO;
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + FDIRETORIO + ';';
  adoDataSet1 := TadoDataSet.Create(nil); // CoRecordSet.Create;
  // AdoDataSet1.Connection := AdoConnection1;
  adoDataSet1.ConnectionString := ConnStr;
  adoDataSet1.CommandType := CmdText;
  adoDataSet1.CommandText := fsqlstr;
  adoDataSet1.CursorLocation := clUseClient;
  adoDataSet1.Active := true;

end;

function TAsyncAtividade.Normal_HExtra(thoras, tsal: double): double;
begin
  if thoras = 0 then
    result := 0
  else
    result := ptRound((thoras * ((tsal / 220) * 1.5)), 2);

end;

function TAsyncAtividade.Noturno_HExtra(thoras, tsal: double): double;
begin
  if thoras = 0 then
    result := 0
  else
    result := ptRound((thoras * ((tsal / 220) * 2.25)), 2);

end;

function TAsyncAtividade.Domingo_HExtra(thoras, tsal: double): double;
begin
  if thoras = 0 then
    result := 0
  else
  begin
    result := ptRound((thoras * ((tsal / 220) * 2.0)), 2);
  end;

end;

procedure TAsyncAtividade.OnTerminate(Sender: TObject);
begin
  fim_Thread := true;
  Synchronize(DoHandleException);
  FreeAndNil(self);

end;

procedure TAsyncAtividade.PrepareDadosBrutos;
var
  i, j: Integer;
  // dias: integer;

  // str: string;
  efetivas, adcs, diarias, horasfe, horas50: double;
  noturno: string;
  ttrab, anomes: string;
  loc_efetivas, loc_adcs, loc_diarias, loc_horasfe, loc_horas50: double;
begin

  // adofolhacalc := TadoDataSet.Create(nil);

  adofolhacalc.Clone(adoDataSet1);
  adofolhacalc.Recordset := nil;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'DIARIAS';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'EFETIVAS';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS50';
    DataType := ftBCD;
  end;

  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'HORASFE';
    DataType := ftBCD;
  end;

  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'DiaReal';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'DIAS_ADC';
    DataType := ftBCD;
  end;

  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'DIAS';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VDIARIAS';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VDIAS_ADC';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORASFE';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORAS50';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VDIARIASN';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORASFEN';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORAS50N';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'VHORAS100N';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'SALARIO';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'SALBRUTO';
    DataType := ftBCD;
  end;

  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'HORASEXTRA';
    DataType := ftBCD;
  end;
  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'ID_OUTRO';
    DataType := ftInteger;
  end;

  for i := 1 to 7 do
  begin
    if (adofolhacalc.FieldDefs.indexof('H' + inttostr(i)) < 0) then
      adofolhacalc.FieldDefs.delete
        ((adofolhacalc.FieldDefs.indexof('H' + inttostr(i))));
  end;
  for i := 1 to 7 do
  begin
    if (adofolhacalc.FieldDefs.indexof('D' + inttostr(i)) < 0) then
      adofolhacalc.FieldDefs.delete
        ((adofolhacalc.FieldDefs.indexof('D' + inttostr(i))));
  end;

  for i := 1 to 7 do
  begin
    if (adofolhacalc.FieldDefs.indexof('AD' + inttostr(i)) < 0) then
      adofolhacalc.FieldDefs.delete
        ((adofolhacalc.FieldDefs.indexof('AD' + inttostr(i))));
  end;
  for i := 1 to 7 do
  begin
    if (adofolhacalc.FieldDefs.indexof('HX' + inttostr(i)) < 0) then
      adofolhacalc.FieldDefs.delete
        ((adofolhacalc.FieldDefs.indexof('HX' + inttostr(i))));
  end;
  for i := 1 to 7 do
  begin
    if (adofolhacalc.FieldDefs.indexof('FE' + inttostr(i)) < 0) then
      adofolhacalc.FieldDefs.delete
        ((adofolhacalc.FieldDefs.indexof('FE' + inttostr(i))));
  end;

  { with adofolhacalc.FieldDefs.AddFieldDef do
    begin
    Name := 'NOME';
    DataType := ftString;
    size := 45;
    end; }
  adofolhacalc.CreateDataSet;
  // adofolhacapa := TadoDataSet.Create(nil);
  adofolhacapa.Clone(adofolhacalc);
  adofolhacapa.Recordset := nil;
  adofolhacapa.CreateDataSet;

  adcs := 0;
  diarias := 0;
  horasfe := 0;
  horas50 := 0;
  efetivas := 0;
  anomes := adoDataSet1.FieldByName('ANOMES').AsString;
  noturno := adoDataSet1.FieldByName('NOTURNO').AsString;
  adoDataSet1.First;
  while not adoDataSet1.eof and (not terminated) do
  begin
    ttrab := adoDataSet1.FieldByName('TRAB').AsString;
    noturno := adoDataSet1.FieldByName('NOTURNO').AsString;
    anomes := adoDataSet1.FieldByName('ANOMES').AsString;
    adcs := 0;
    diarias := 0;
    horasfe := 0;
    horas50 := 0;
    efetivas := 0;

    while not adoDataSet1.eof and
      (ttrab = adoDataSet1.FieldByName('TRAB').AsString) and not terminated do
    begin

      loc_efetivas := adoDataSet1.FieldByName('H1').AsFloat +
        adoDataSet1.FieldByName('H2').AsFloat + adoDataSet1.FieldByName('H3')
        .AsFloat + adoDataSet1.FieldByName('H4').AsFloat +
        adoDataSet1.FieldByName('H5').AsFloat + adoDataSet1.FieldByName('H6')
        .AsFloat + adoDataSet1.FieldByName('H7').AsFloat;

      loc_adcs := adoDataSet1.FieldByName('AD1').AsFloat +
        adoDataSet1.FieldByName('AD2').AsFloat + adoDataSet1.FieldByName('AD3')
        .AsFloat + adoDataSet1.FieldByName('AD4').AsFloat +
        adoDataSet1.FieldByName('AD5').AsFloat + adoDataSet1.FieldByName('AD6')
        .AsFloat + adoDataSet1.FieldByName('AD7').AsFloat;

      loc_diarias := adoDataSet1.FieldByName('D1').AsFloat +
        adoDataSet1.FieldByName('D2').AsFloat + adoDataSet1.FieldByName('D3')
        .AsFloat + adoDataSet1.FieldByName('D4').AsFloat +
        adoDataSet1.FieldByName('D5').AsFloat + adoDataSet1.FieldByName('D6')
        .AsFloat + adoDataSet1.FieldByName('D7').AsFloat;

      loc_horas50 := adoDataSet1.FieldByName('HX1').AsFloat +
        adoDataSet1.FieldByName('HX2').AsFloat + adoDataSet1.FieldByName('HX3')
        .AsFloat + adoDataSet1.FieldByName('HX4').AsFloat +
        adoDataSet1.FieldByName('HX5').AsFloat + adoDataSet1.FieldByName('HX6')
        .AsFloat + adoDataSet1.FieldByName('HX7').AsFloat;
      loc_horasfe := adoDataSet1.FieldByName('FE1').AsFloat +
        adoDataSet1.FieldByName('FE2').AsFloat + adoDataSet1.FieldByName('FE3')
        .AsFloat + adoDataSet1.FieldByName('FE4').AsFloat +
        adoDataSet1.FieldByName('FE5').AsFloat + adoDataSet1.FieldByName('FE6')
        .AsFloat + adoDataSet1.FieldByName('FE7').AsFloat;

      if (loc_efetivas = 0) and (loc_adcs = 0) and (loc_diarias = 0) and
        (loc_horas50 = 0) and (loc_horasfe = 0) then
      begin
        adoDataSet1.Next;
        continue;
      end;

      adofolhacalc.Insert;
      for j := 0 to adoDataSet1.Fields.Count - 1 do
      begin
        if (adofolhacalc.FieldDefs.indexof(adoDataSet1.Fields[j]
          .DisplayName) < 0) then
          continue;
        adofolhacalc.FieldByName(adoDataSet1.Fields[j].DisplayName).Value :=
          adoDataSet1.FieldByName(adoDataSet1.Fields[j].DisplayName).Value;
      end;
      adofolhacalc.FieldByName('DIAS_ADC').AsFloat := loc_adcs;
      adofolhacalc.FieldByName('DIARIAS').AsFloat := loc_diarias;
      adofolhacalc.FieldByName('EFETIVAS').AsFloat := loc_efetivas;
      adofolhacalc.FieldByName('HORAS50').AsFloat := loc_horas50;
      adofolhacalc.FieldByName('HORASFE').AsFloat := loc_horasfe;

      adcs := adcs + adofolhacalc.FieldByName('DIAS_ADC').AsFloat;
      diarias := diarias + adofolhacalc.FieldByName('DIARIAS').AsFloat;
      horasfe := horasfe + adofolhacalc.FieldByName('HORASFE').AsFloat;
      horas50 := horas50 + adofolhacalc.FieldByName('HORAS50').AsFloat;
      efetivas := efetivas + adofolhacalc.FieldByName('EFETIVAS').AsFloat;
      adofolhacalc.Post;
      adoDataSet1.Next;
    end;

    adofolhacapa.Insert;
    adofolhacapa.FieldByName('TRAB').AsString := ttrab;
    adofolhacapa.FieldByName('DIAS_ADC').AsFloat := adcs;
    adofolhacapa.FieldByName('DIARIAS').AsFloat := diarias;
    adofolhacapa.FieldByName('HORASFE').AsFloat := horasfe;
    adofolhacapa.FieldByName('HORAS50').AsFloat := horas50;
    adofolhacapa.FieldByName('EFETIVAS').AsFloat := efetivas;
    adofolhacapa.FieldByName('ANOMES').AsString := anomes;
    adofolhacapa.Post;
  end;

end;

function TAsyncAtividade.SalBaseCalc(ttrab, anomes: string): TobjSalario;
var
  fator, tperc_reaj: double;
  tsal, tperc_confianca, salmin_calc, residuo: double;
  SalMIn: double;
  dias: double;
  // date_pesq: Tdate;
  i: Integer;
begin
  result := TobjSalario.Create;
  dias := DaysinMonth(fim);
  if dias = 0 then
    exit;

  // adocltCad.Filter := 'CODCAD = ' + QuotedStr(ttrab);
  // adocltCad.Filtered := true;
  if AdoCltCad.RecordCOunt > 0 then
    fator := AdoCltCad.FieldByName('SALBASE').AsFloat;

  SalMIn := Valor_SalMin;
  // .AsDatetime);
  if fator = 0 then
    fator := 1;
  adoCltReaj.Filter := 'TRAB = ' + QuotedStr(ttrab);
  adoCltReaj.Filtered := true;

  tperc_confianca := 0;
  salmin_calc := 0;
  residuo := 0;
  while (not adoCltReaj.eof) and (adoCltReaj.FieldByName('DATA').asDateTime
    <= fim) do
  begin
    tperc_confianca := adoCltReaj.FieldByName('PERCCONF').AsFloat;
    if tperc_confianca < 0 then
      tperc_confianca := tperc_confianca * -1;

    tperc_reaj := adoCltReaj.FieldByName('REAJ_CALC').AsFloat;
    tperc_reaj := tperc_reaj + tperc_confianca;

    fator := ptRound(fator * (1 + (tperc_reaj / 100)), 4);

    if (adoCltReaj.FieldByName('MIN_CALC').AsFloat <> 0) then
      salmin_calc := adoCltReaj.FieldByName('MIN_CALC').AsFloat;

    if (adoCltReaj.FieldByName('MIN_CALC').AsFloat = 0) and
      (adoCltReaj.FieldByName('REAJ_CALC').AsFloat = 0) and
      (adoCltReaj.FieldByName('PERCCONF').AsFloat = 0) then
    begin
      salmin_calc := 0;
      residuo := 0;
    end;
    if (adoCltReaj.FieldByName('RESIDUO').AsFloat <> 0) then
      residuo := adoCltReaj.FieldByName('RESIDUO').AsFloat;

    adoCltReaj.Next;
  end;

  if (salmin_calc <> 0) then
    tsal := ptRound(fator * salmin_calc, 2)
  else
    tsal := ptRound(fator * SalMIn, 2);
  tsal := tsal + residuo;

  result.salbase := tsal;
  result.diareal := ptRound(result.salbase / dias, 4);

end;

procedure TAsyncAtividade.SetDiretorio(const Value: string);
begin
  FDIRETORIO := Value;
end;

procedure TAsyncAtividade.SetFim(const Value: Tdate);
begin
  FFim := Value;
end;

procedure TAsyncAtividade.SetInicio(const Value: Tdate);
begin
  FInicio := Value;
end;

{ TobjSalario }

end.

{
  // duplicar record...
  CopyRecord;
  var varCopyData: Variant;
  i: Integer;
  begin
  with DataSource.DataSet do
  begin
  varCopyData := VarArrayCreate([0, FieldCount-1], varVariant);
  for i := 0 to FieldCount-1 do
  varCopyData[i] := Fields[i].Value;

  Insert;

  for i := 0 to FieldCount-1 do
  Fields[i].Value := varCopyData[i];
  end;
  end;

}
