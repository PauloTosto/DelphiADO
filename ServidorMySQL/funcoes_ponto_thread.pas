unit funcoes_ponto_thread;

interface

uses Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, AdoInt, AdoDb, DB, DBXJSON, funcoes_uti, classes_uti, ExtCtrls,
  DateUtils, System.Contnrs,
  System.JSON, funcoes_server, funcoes_trab_cliente,  ActiveX; // AsyncCalls

type

  { TGerenciadorRecurso = class
    private
    FRecurso : TObjectList;
    FMultiReadExclusiveWrite : TMultiReadExclusiveWriteSynchronizer;
    public
    function AdicionarObjeto(AObjeto : TObject):integer;
    function PegarObjeto(const AIdx : Integer):TObject;
    constructor Create;
    destructor Free;
    end;
  }




  TobjMeses = Class(TObject)
    primeirodia, ultimodia: Tdate;
    anomes: string;
  End;
  // TIAsyncCallArray = array of IAsyncCall;
  // TIAsyncCallArrays = array of TIAsyncCallArray;

  TobjSalario = Class(TObject)
    salbase, diareal: double;
  End;

  TAdoObjects = Class(TObject)
    adofolhacalc, adofolhacapa: TadoDataSet;
  End;

  TPesquisaPonto = class(TComponent)
  private
    FIncluiDemitidos: Boolean;
    adocltCad: TadoDataSet;
    adocltreaj: TadoDataSet;
    // adoGratif: TadoDataSet;
    ofolha: TAtualizaFolha_Cliente;
    oLista, ListaQuery, ListaRetorno: TList;
    Count: Integer;
    function Domingo_HExtra(thoras, tsal: double): double;

    function Normal_HExtra(thoras, tsal: double): double;

    function Noturno_HExtra(thoras, tsal: double): double;

    function PegMeses(data1, data2: Tdate): TList;

    function SalBaseCalc(ttrab: string; anomes: string; listadata: TList;
      adocltreaj: TadoDataSet): TobjSalario;

    // function salbase(ttrab: string; anomes: string; listadata: TList;
    // adocltreaj: TadoDataSet): TobjSalario;
    function StrPegPontoAtividades(inicio, fim: TDateTime): String;
    function PegCltPontoSalario(inicio, fim: TDateTime): TadoDataSet;
    function PegPontoAtividades(inicio, fim: TDateTime): TadoDataSet;

    procedure CalculeAtividade(adofolhacalc, adofolhacapa: TadoDataSet;
      oLista: TList);

  public
    fimprocedimento : Boolean;
    AdoOrganizado : TadoDataSet;
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    function ChameTodosProcedimentos(inicio, fim: TDateTime):Boolean;


    function SalariosTrab(inicio, fim: TDateTime): TadoDataSet;
    function SalariosAtividade(inicio, fim: TDateTime): TadoDataSet;

    function AssyncSalariosAtividade(inicio, fim: TDateTime): TadoDataSet;

    function SalariosAtividade_TThread(inicio, fim: TDateTime): TadoDataSet;

    function OrganizeAtividade(adofolhacalc: TadoDataSet): TadoDataSet;
    // published
    property IncluiDemitidos: Boolean read FIncluiDemitidos
      write FIncluiDemitidos;

  end;

  TAsyncAtividade = class(TThread)
  private

    fsqlstr: string;
    FSERVIDOR_IP: string;
    FPATH_BASICO: string;
    FUD_SERVER: string;
    FException: Exception;
    FInicio, FFim: Tdate;
    adofolhacapa, adofolhacalc, adoDataSet1: TadoDataSet;
    oPesquisaPonto: TPesquisaPonto;
    procedure DoHandleException;
    procedure DoTerminate;
    procedure SetInicio(const Value: Tdate);
    procedure SetFim(const Value: Tdate);
    procedure PrepareDadosBrutos;
    procedure LeiaDados;

  public
    // OleVariant : oleVariant;
    fim_Thread: Boolean;

    procedure Execute; override;
    constructor Create(const CreateSuspended: Boolean; const Sqlstr: string;
      const SERVIDOR_IP: string; UD_SERVER: String; const PATH_BASICO: string;
      var oAdoFolhaCalc, oAdoFolhaCapa: TadoDataSet);

    procedure HandleException; virtual;
    property inicio: Tdate read FInicio write SetInicio;
    property fim: Tdate read FFim write SetFim;
    procedure OnTerminate(Sender: TObject);

  end;

implementation

uses u_dmadofinan;

{ function TGerenciadorRecurso.AdicionarObjeto(AObjeto: TObject):integer;
  begin
  Self.FMultiReadExclusiveWrite.BeginWrite();
  try
  Result := Self.FRecurso.Add(AObjeto);
  finally
  Self.FMultiReadExclusiveWrite.EndWrite();
  end;
  end;

  constructor TGerenciadorRecurso.Create;
  begin
  Self.FRecurso := TObjectList.Create;
  Self.FRecurso.OwnsObjects := true;
  Self.FMultiReadExclusiveWrite := TMultiReadExclusiveWriteSynchronizer.Create;
  end;

  destructor TGerenciadorRecurso.Free;
  begin
  Self.FRecurso.Free;
  Self.FMultiReadExclusiveWrite.Free;
  end;

  function TGerenciadorRecurso.PegarObjeto(const AIdx: Integer): TObject;
  begin
  Self.FMultiReadExclusiveWrite.BeginRead();
  try
  Result := Self.FRecurso.Items[AIdx];
  finally
  Self.FMultiReadExclusiveWrite.EndRead();
  end;
  end;

}





{ TPesquisaPonto }

procedure TPesquisaPonto.CalculeAtividade(adofolhacalc,
  adofolhacapa: TadoDataSet; oLista: TList);
var
  objSalario: TobjSalario;
  efetivas, adcs, diarias, horasfe, horas50: double;
  vadcs, vdiarias, vhorasfe, vhoras50, vadcNoturno: double;
  vadcs_r, vdiarias_r, vhorasfe_r, vhoras50_r, vadcNoturno_r: double;
  noturno: string;
  ttrab, anomes: string;
  i: Integer;
  bmark, bmarkmaior: TBytes;
  nometrabalhador, str: string;
begin
  adofolhacapa.SORT := 'ANOMES,TRAB';
  adofolhacapa.First;
  ttrab := '';
  anomes := '';

  while not adofolhacapa.eof do
  begin
    if (anomes <> adofolhacapa.FieldByName('ANOMES').AsString) then
    begin
      for i := 0 to oLista.Count - 1 do
        if (TobjMeses(oLista[i]).anomes = adofolhacapa.FieldByName('ANOMES')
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
      anomes := adofolhacapa.FieldByName('ANOMES').AsString;
    end;

    adofolhacalc.Filtered := false;
    adofolhacalc.Filter := '(TRAB = ' +
      QuotedStr(adofolhacapa.FieldByName('TRAB').AsString) + ') and ' +
      ' (ANOMES = ' + QuotedStr(adofolhacapa.FieldByName('ANOMES').AsString) +
      ') '; // + ' AND (NOTURNO  = NULL)';
    adofolhacalc.Filtered := true;
    adofolhacalc.First;
    // caso dos demitidos
    if ((FIncluiDemitidos = false) and
      (CLTCAD_Demi(adofolhacalc.FieldByName('TRAB').AsString) <> DAtaVazia) and
      (formatDateTime('yyyymm', CLTCAD_Demi(adofolhacalc.FieldByName('TRAB')
      .AsString)) <= adofolhacalc.FieldByName('ANOMES').AsString)) then
    begin
      while not adofolhacalc.eof do
      begin
        adofolhacalc.delete;
      end;
      adofolhacapa.Next;
      continue;
    end;
    objSalario := SalBaseCalc(adofolhacalc.FieldByName('TRAB').AsString,
      adofolhacalc.FieldByName('ANOMES').AsString, oLista, adocltreaj);
    ttrab := adofolhacalc.FieldByName('TRAB').AsString;
    // pega os valores da "capa" do trabalhador e calcula (depois delete esse registro)
 //   nometrabalhador := CLTCadNome(ttrab);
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

    while (not adofolhacalc.eof) do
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

      adofolhacalc.POst;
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

      adofolhacalc.POst;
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

      adofolhacalc.POst;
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

      adofolhacalc.POst;
    end;
    if (vadcs_r <> 0) then
    begin
      adofolhacalc.SORT := 'VDIAS_ADC DESC';
      adofolhacalc.First;
      adofolhacalc.Edit;
      adofolhacalc.FieldByName('VDIAS_ADC').AsFloat :=
        adofolhacalc.FieldByName('VDIAS_ADC').AsFloat + vadcs_r;
      adofolhacalc.POst;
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

      adofolhacalc.POst;
    end;

    adofolhacalc.SORT := '';
    adofolhacapa.Next;
  end;

  adofolhacalc.Filtered := false;
end;

function TPesquisaPonto.ChameTodosProcedimentos(inicio, fim: TDateTime): Boolean;
begin
FimProcedimento := false;
AdoOrganizado := nil;
try
   AdoOrganizado := SalariosAtividade_TThread(inicio, fim);
   AdoOrganizado := OrganizeAtividade(AdoOrganizado);
finally
  FimProcedimento := true;
end;

end;

function TPesquisaPonto.AssyncSalariosAtividade(inicio, fim: TDateTime)
  : TadoDataSet;

  procedure AssyncPrepareDadosBrutos(adoObj: TAdoObjects);
  var
    i, j: Integer;
    efetivas, adcs, diarias, horasfe, horas50: double;
    noturno: string;
    ttrab, anomes: string;
    adoDataSet1: TadoDataSet;
    adofolhacapa: TadoDataSet;
    adofolhacalc: TadoDataSet;

  begin

    // adoDataSet1 := adoObj.adoDataSet1;
    // adofolhacalc := adoObj.adofolhacalc;
    // adofolhacapa := adoObj.adofolhacapa;

    adcs := 0;
    diarias := 0;
    horasfe := 0;
    horas50 := 0;
    efetivas := 0;
    anomes := adoDataSet1.FieldByName('ANOMES').AsString;
    noturno := adoDataSet1.FieldByName('NOTURNO').AsString;
    adoDataSet1.First;
    while not adoDataSet1.eof do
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
        (ttrab = adoDataSet1.FieldByName('TRAB').AsString) do
      begin
        adofolhacalc.Insert;
        for j := 0 to adoDataSet1.Fields.Count - 1 do
        begin
          if (adofolhacalc.FieldDefs.indexof(adoDataSet1.Fields[j]
            .DisplayName) < 0) then
            continue;
          adofolhacalc.FieldByName(adoDataSet1.Fields[j].DisplayName).Value :=
            adoDataSet1.FieldByName(adoDataSet1.Fields[j].DisplayName).Value;
        end;
        adofolhacalc.FieldByName('DIAS_ADC').AsFloat :=
          adoDataSet1.FieldByName('AD1').AsFloat + adoDataSet1.FieldByName
          ('AD2').AsFloat + adoDataSet1.FieldByName('AD3').AsFloat +
          adoDataSet1.FieldByName('AD4').AsFloat + adoDataSet1.FieldByName
          ('AD5').AsFloat + adoDataSet1.FieldByName('AD6').AsFloat +
          adoDataSet1.FieldByName('AD7').AsFloat;
        adofolhacalc.FieldByName('DIARIAS').AsFloat :=
          adoDataSet1.FieldByName('D1').AsFloat + adoDataSet1.FieldByName('D2')
          .AsFloat + adoDataSet1.FieldByName('D3').AsFloat +
          adoDataSet1.FieldByName('D4').AsFloat + adoDataSet1.FieldByName('D5')
          .AsFloat + adoDataSet1.FieldByName('D6').AsFloat +
          adoDataSet1.FieldByName('D7').AsFloat;
        adofolhacalc.FieldByName('EFETIVAS').AsFloat :=
          adoDataSet1.FieldByName('H1').AsFloat + adoDataSet1.FieldByName('H2')
          .AsFloat + adoDataSet1.FieldByName('H3').AsFloat +
          adoDataSet1.FieldByName('H4').AsFloat + adoDataSet1.FieldByName('H5')
          .AsFloat + adoDataSet1.FieldByName('H6').AsFloat +
          adoDataSet1.FieldByName('H7').AsFloat;
        adofolhacalc.FieldByName('HORAS50').AsFloat :=
          adoDataSet1.FieldByName('HX1').AsFloat + adoDataSet1.FieldByName
          ('HX2').AsFloat + adoDataSet1.FieldByName('HX3').AsFloat +
          adoDataSet1.FieldByName('HX4').AsFloat + adoDataSet1.FieldByName
          ('HX5').AsFloat + adoDataSet1.FieldByName('HX6').AsFloat +
          adoDataSet1.FieldByName('HX7').AsFloat;
        adofolhacalc.FieldByName('HORASFE').AsFloat :=
          adoDataSet1.FieldByName('FE1').AsFloat + adoDataSet1.FieldByName
          ('FE2').AsFloat + adoDataSet1.FieldByName('FE3').AsFloat +
          adoDataSet1.FieldByName('FE4').AsFloat + adoDataSet1.FieldByName
          ('FE5').AsFloat + adoDataSet1.FieldByName('FE6').AsFloat +
          adoDataSet1.FieldByName('FE7').AsFloat;

        adcs := adcs + adofolhacalc.FieldByName('DIAS_ADC').AsFloat;
        diarias := diarias + adofolhacalc.FieldByName('DIARIAS').AsFloat;
        horasfe := horasfe + adofolhacalc.FieldByName('HORASFE').AsFloat;
        horas50 := horas50 + adofolhacalc.FieldByName('HORAS50').AsFloat;
        efetivas := efetivas + adofolhacalc.FieldByName('EFETIVAS').AsFloat;
        adofolhacalc.POst;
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
      adofolhacapa.POst;
    end;

  end;

  procedure AssyncCalculeAtividade(adofolhacalc, adofolhacapa: TadoDataSet;
    oLista: TList);
  var
    objSalario: TobjSalario;
    efetivas, adcs, diarias, horasfe, horas50: double;
    vadcs, vdiarias, vhorasfe, vhoras50, vadcNoturno: double;
    vadcs_r, vdiarias_r, vhorasfe_r, vhoras50_r, vadcNoturno_r: double;
    noturno: string;
    ttrab, anomes: string;
    i: Integer;
    bmark, bmarkmaior: TBytes;
    nometrabalhador, str: string;
  begin
    adofolhacapa.SORT := 'ANOMES,TRAB';
    adofolhacapa.First;
    ttrab := '';
    anomes := '';

    while not adofolhacapa.eof do
    begin
      if (anomes <> adofolhacapa.FieldByName('ANOMES').AsString) then
      begin
        for i := 0 to oLista.Count - 1 do
          if (TobjMeses(oLista[i]).anomes = adofolhacapa.FieldByName('ANOMES')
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
        anomes := adofolhacapa.FieldByName('ANOMES').AsString;
      end;

      adofolhacalc.Filtered := false;
      adofolhacalc.Filter := '(TRAB = ' +
        QuotedStr(adofolhacapa.FieldByName('TRAB').AsString) + ') and ' +
        ' (ANOMES = ' + QuotedStr(adofolhacapa.FieldByName('ANOMES').AsString) +
        ') '; // + ' AND (NOTURNO  = NULL)';
      adofolhacalc.Filtered := true;
      adofolhacalc.First;
      // caso dos demitidos
      if ((FIncluiDemitidos = false) and
        (CLTCAD_Demi(adofolhacalc.FieldByName('TRAB').AsString) <> DAtaVazia)
        and (formatDateTime('yyyymm',
        CLTCAD_Demi(adofolhacalc.FieldByName('TRAB').AsString)) <=
        adofolhacalc.FieldByName('ANOMES').AsString)) then
      begin
        while not adofolhacalc.eof do
        begin
          adofolhacalc.delete;
        end;
        adofolhacapa.Next;
        continue;
      end;
      objSalario := SalBaseCalc(adofolhacalc.FieldByName('TRAB').AsString,
        adofolhacalc.FieldByName('ANOMES').AsString, oLista, adocltreaj);
      ttrab := adofolhacalc.FieldByName('TRAB').AsString;
      // pega os valores da "capa" do trabalhador e calcula (depois delete esse registro)
      nometrabalhador := CLTCadNome(ttrab);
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

      while (not adofolhacalc.eof) do
      begin
        adofolhacalc.Edit;
        adofolhacalc.FieldByName('NOME').AsString := nometrabalhador;
        adofolhacalc.FieldByName('DIAREAL').AsFloat := objSalario.diareal;
        adofolhacalc.FieldByName('DIAS').AsFloat :=
          ptRound((adofolhacalc.FieldByName('DIARIAS').AsFloat / 8), 3);
        if adofolhacalc.FieldByName('DIARIAS').AsFloat <> 0 then
        begin
          adofolhacalc.FieldByName('VDIARIAS').AsFloat :=
            ptRound((adofolhacalc.FieldByName('DIARIAS').AsFloat / diarias) *
            vdiarias, 2);
          vdiarias_r := vdiarias_r - adofolhacalc.FieldByName
            ('VDIARIAS').AsFloat;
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
          vhorasfe_r := vhorasfe_r - adofolhacalc.FieldByName
            ('VHORASFE').AsFloat;
        end;
        if (adofolhacalc.FieldByName('HORAS50').AsFloat <> 0) and (horas50 <> 0)
        then
        begin
          adofolhacalc.FieldByName('VHORAS50').AsFloat :=
            ptRound((adofolhacalc.FieldByName('HORAS50').AsFloat / horas50) *
            vhoras50, 2);
          vhoras50_r := vhoras50_r - adofolhacalc.FieldByName
            ('VHORAS50').AsFloat;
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
          adofolhacalc.FieldByName('VHORASFE').AsFloat +
          adofolhacalc.FieldByName('VHORAS50').AsFloat;

        if (vadcNoturno <> 0) then
        begin
          adofolhacalc.FieldByName('HORASEXTRA').AsFloat :=
            adofolhacalc.FieldByName('HORASEXTRA').AsFloat +
            adofolhacalc.FieldByName('VHORAS100N').AsFloat;
        end;

        adofolhacalc.POst;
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

        adofolhacalc.POst;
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

        adofolhacalc.POst;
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

        adofolhacalc.POst;
      end;
      if (vadcs_r <> 0) then
      begin
        adofolhacalc.SORT := 'VDIAS_ADC DESC';
        adofolhacalc.First;
        adofolhacalc.Edit;
        adofolhacalc.FieldByName('VDIAS_ADC').AsFloat :=
          adofolhacalc.FieldByName('VDIAS_ADC').AsFloat + vadcs_r;
        adofolhacalc.POst;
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

        adofolhacalc.POst;
      end;

      adofolhacalc.SORT := '';
      adofolhacapa.Next;
    end;

    adofolhacalc.Filtered := false;
  end;

var
  i, j: Integer;
  dias: Integer;
  ListaDiasIniciais: TStrings;
  objSalario: TobjSalario;

  adodataset: TadoDataSet;

  str: string;
  oPesqP: TPesquisaPonto;

  adoDataSet1: TadoDataSet;
  adofolhacapa: TadoDataSet;
  adofolhacalc: TadoDataSet;

  efetivas, adcs, diarias, horasfe, horas50: double;
  noturno: string;
  ttrab, anomes: string;
  oatividade: TAsyncAtividade;
 // a: IAsyncCall;
  // Args: array[0..2] of TVArRec;
 // ListaSync: array of IAsyncCall;
  adoObj: TAdoObjects;
begin
  result := nil;
  Count := -1;
  oLista := PegMeses(inicio, fim);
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

  adofolhacalc := TadoDataSet.Create(nil);

  adofolhacalc.Clone(TadoDataSet(ListaQuery[0]));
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
    Name := 'NOME';
    DataType := ftString;
    size := 45;
  end;
  adofolhacalc.CreateDataSet;
  adofolhacapa := TadoDataSet.Create(nil);
  adofolhacapa.Clone(adofolhacalc);
  adofolhacapa.Recordset := nil;
  adofolhacapa.CreateDataSet;
  //SetLength(ListaSync, ListaQuery.Count); // : array of IAsyncCall;
  for i := 0 to ListaQuery.Count - 1 do
  begin
    adoDataSet1 := TadoDataSet(ListaQuery[i]);
    adoObj := TAdoObjects.Create;
    // adoObj.adoDataSet1 := TadoDataSet.Create(nil);
    // adoObj.adoDataSet1.Clone(adoDataSet1);
    adoObj.adofolhacalc := TadoDataSet.Create(nil);
    adoObj.adofolhacalc.Clone(adofolhacalc);
    adoObj.adofolhacapa := TadoDataSet.Create(nil);
    adoObj.adofolhacapa.Clone(adofolhacapa);
    //ListaSync[i] := AsyncCall(@AssyncPrepareDadosBrutos, [adoObj]);
    // a := LocalAsyncCall(@AssyncPrepareDadosBrutos);
    // do something
    // a.Sync;

    { oatividade := TAsyncAtividade.Create(true);
      oatividade.AdoFolhaCapa := AdoFolhaCapa;
      oatividade.adoFolhaCalc := adoFolhaCalc;
      oatividade.AdoDataSet1 := AdoDataSet1;
      oatividade.FreeOnTerminate := false;
      oatividade.Resume; }
  end;
  //AsyncMultiSync(ListaSync);
  // cp    LocalAsyncExec(@AssyncPrepareDadosBrutos, Application.ProcessMessages);
  // function AsyncMultiSync(const List: array of IAsyncCall; WaitAll: Boolean = True;
  // Milliseconds: Cardinal = INFINITE): Cardinal;

  // a.Sync;
  // while oatividade.fim = false do  Application.ProcessMessages;

  { ExportExcel := TExportExcel.Create(true);

    ExportExcel.CreateTExcel_Balancete(oFiltro.oTable, oFiltro.DBGrid,rgTipoBalanco.ItemIndex);
    ExportExcel.FileName := SaveDialog1.FileName;
    ExportExcel.tperiodo := tperiodo;
    ExportExcel.ultimafolha := ultimafolha;
    ExportExcel.titulo :=     'BALANCETE ANALITICO';
    ExportExcel.Nome_Empresa := Nome_Empresa;
    // sbInterrompeExcel.Visible := true;

    //  ExportExcel.FreeOnTerminate := true; // true
    ExportExcel.Resume; }

  { for i := 0 to ListaQuery.Count - 1 do
    begin
    AdoDataSet1 := TadoDataSet(ListaQuery[i]);
    adcs := 0;
    diarias := 0;
    horasfe := 0;
    horas50 := 0;
    efetivas := 0;
    anomes := AdoDataSet1.FieldByName('ANOMES').AsString;
    noturno := AdoDataSet1.FieldByName('NOTURNO').AsString;
    AdoDataSet1.First;
    while not AdoDataSet1.eof do
    begin
    ttrab := AdoDataSet1.FieldByName('TRAB').AsString;
    noturno := AdoDataSet1.FieldByName('NOTURNO').AsString;
    anomes := AdoDataSet1.FieldByName('ANOMES').AsString;
    adcs := 0;
    diarias := 0;
    horasfe := 0;
    horas50 := 0;
    efetivas := 0;

    while not AdoDataSet1.eof and
    (ttrab = AdoDataSet1.FieldByName('TRAB').AsString) do
    begin
    adoFolhaCalc.Insert;
    for j := 0 to AdoDataSet1.Fields.Count - 1 do
    begin
    if (adoFolhaCalc.FieldDefs.indexof(AdoDataSet1.Fields[j]
    .DisplayName) < 0) then
    continue;
    adoFolhaCalc.FieldByName(AdoDataSet1.Fields[j].DisplayName).Value :=
    AdoDataSet1.FieldByName(AdoDataSet1.Fields[j].DisplayName).Value;
    end;
    adoFolhaCalc.FieldByName('DIAS_ADC').AsFloat :=
    AdoDataSet1.FieldByName('AD1').AsFloat + AdoDataSet1.FieldByName
    ('AD2').AsFloat + AdoDataSet1.FieldByName('AD3').AsFloat +
    AdoDataSet1.FieldByName('AD4').AsFloat + AdoDataSet1.FieldByName
    ('AD5').AsFloat + AdoDataSet1.FieldByName('AD6').AsFloat +
    AdoDataSet1.FieldByName('AD7').AsFloat;
    adoFolhaCalc.FieldByName('DIARIAS').AsFloat :=
    AdoDataSet1.FieldByName('D1').AsFloat + AdoDataSet1.FieldByName('D2')
    .AsFloat + AdoDataSet1.FieldByName('D3').AsFloat +
    AdoDataSet1.FieldByName('D4').AsFloat + AdoDataSet1.FieldByName('D5')
    .AsFloat + AdoDataSet1.FieldByName('D6').AsFloat +
    AdoDataSet1.FieldByName('D7').AsFloat;
    adoFolhaCalc.FieldByName('EFETIVAS').AsFloat :=
    AdoDataSet1.FieldByName('H1').AsFloat + AdoDataSet1.FieldByName('H2')
    .AsFloat + AdoDataSet1.FieldByName('H3').AsFloat +
    AdoDataSet1.FieldByName('H4').AsFloat + AdoDataSet1.FieldByName('H5')
    .AsFloat + AdoDataSet1.FieldByName('H6').AsFloat +
    AdoDataSet1.FieldByName('H7').AsFloat;
    adoFolhaCalc.FieldByName('HORAS50').AsFloat :=
    AdoDataSet1.FieldByName('HX1').AsFloat + AdoDataSet1.FieldByName
    ('HX2').AsFloat + AdoDataSet1.FieldByName('HX3').AsFloat +
    AdoDataSet1.FieldByName('HX4').AsFloat + AdoDataSet1.FieldByName
    ('HX5').AsFloat + AdoDataSet1.FieldByName('HX6').AsFloat +
    AdoDataSet1.FieldByName('HX7').AsFloat;
    adoFolhaCalc.FieldByName('HORASFE').AsFloat :=
    AdoDataSet1.FieldByName('FE1').AsFloat + AdoDataSet1.FieldByName
    ('FE2').AsFloat + AdoDataSet1.FieldByName('FE3').AsFloat +
    AdoDataSet1.FieldByName('FE4').AsFloat + AdoDataSet1.FieldByName
    ('FE5').AsFloat + AdoDataSet1.FieldByName('FE6').AsFloat +
    AdoDataSet1.FieldByName('FE7').AsFloat;

    adcs := adcs + adoFolhaCalc.FieldByName('DIAS_ADC').AsFloat;
    diarias := diarias + adoFolhaCalc.FieldByName('DIARIAS').AsFloat;
    horasfe := horasfe + adoFolhaCalc.FieldByName('HORASFE').AsFloat;
    horas50 := horas50 + adoFolhaCalc.FieldByName('HORAS50').AsFloat;
    efetivas := efetivas + adoFolhaCalc.FieldByName('EFETIVAS').AsFloat;
    adoFolhaCalc.POst;
    AdoDataSet1.Next;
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
  }
  AssyncCalculeAtividade(adofolhacalc, adofolhacapa, oLista);

  //
  result := adofolhacalc;

end;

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

function TPesquisaPonto.OrganizeAtividade(adofolhacalc: TadoDataSet)
  : TadoDataSet;
var
  adoOrganizado: TadoDataSet;
  efetivas: double;
  ok, tnum_mod, tcodser, tsetor, tgleba, tquadra: string;
  vdiarias, vhoras50, vhorasfe, vdias_adc, vhoras100: double;
  ultimadata, inicio, fim: TDateTime;
  condicaodata: Boolean;
begin
  adoOrganizado := TadoDataSet.Create(self);
  adoOrganizado.Clone(adofolhacalc);
  adoOrganizado.Recordset := nil;
  adoOrganizado.CreateDataSet;
  adofolhacalc.SORT := 'NUM_MOD,CODSER,SETOR,GLEBA,QUADRA,INICIO';
  adofolhacalc.First;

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
    adoOrganizado.Insert;
    adoOrganizado.FieldByName('SETOR').AsString := tsetor;
    adoOrganizado.FieldByName('GLEBA').AsString := tgleba;
    adoOrganizado.FieldByName('QUADRA').AsString := tquadra;
    adoOrganizado.FieldByName('NUM_MOD').AsString := tnum_mod;
    adoOrganizado.FieldByName('CODSER').AsString := tcodser;
    adoOrganizado.FieldByName('INICIO').asDateTime := inicio;
    adoOrganizado.FieldByName('FIM').asDateTime := fim;
    adoOrganizado.FieldByName('OK').AsString := ok;
    adoOrganizado.FieldByName('VDIARIAS').AsFloat := vdiarias;
    adoOrganizado.FieldByName('EFETIVAS').AsFloat := efetivas;
    adoOrganizado.FieldByName('VHORAS50').AsFloat := vhoras50;
    adoOrganizado.FieldByName('VHORASFE').AsFloat := vhorasfe;

    adoOrganizado.FieldByName('VDIAS_ADC').AsFloat := vdias_adc;
    adoOrganizado.FieldByName('VHORAS100N').AsFloat := vhoras100;
    adoOrganizado.FieldByName('SALARIO').AsFloat := vdiarias;
    adoOrganizado.FieldByName('HORASEXTRA').AsFloat := vhoras50 + vhorasfe +
      vhoras100;
    adoOrganizado.FieldByName('SALBRUTO').AsFloat :=  vdiarias +
      adoOrganizado.FieldByName('HORASEXTRA').AsFloat + vdias_adc;

    adoOrganizado.POst;
  end;
  result := adoOrganizado;
end;

function TPesquisaPonto.SalariosAtividade(inicio, fim: TDateTime): TadoDataSet;

var
  i, j: Integer;
  dias: Integer;
  ListaDiasIniciais: TStrings;
  adofolhacalc: TadoDataSet;
  objSalario: TobjSalario;
  oLista, ListaQuery: TList;
  adodataset: TadoDataSet;

  str: string;
  oPesqP: TPesquisaPonto;

  adoDataSet1: TadoDataSet;
  efetivas, adcs, diarias, horasfe, horas50: double;
  noturno: string;
  ttrab, anomes: string;
  adofolhacapa: TadoDataSet;
  fim_: Boolean;
begin
  result := nil;
  // Count := -1;
  oLista := PegMeses(inicio, fim);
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

  adofolhacalc := TadoDataSet.Create(nil);

  adofolhacalc.Clone(TadoDataSet(ListaQuery[0]));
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

  {with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'NOME';
    DataType := ftString;
    size := 45;
  end; }
  adofolhacalc.CreateDataSet;
  adofolhacapa := TadoDataSet.Create(nil);
  adofolhacapa.Clone(adofolhacalc);
  adofolhacapa.Recordset := nil;
  adofolhacapa.CreateDataSet;

  for i := 0 to ListaQuery.Count - 1 do
  begin
    adoDataSet1 := TadoDataSet(ListaQuery[i]);
    adcs := 0;
    diarias := 0;
    horasfe := 0;
    horas50 := 0;
    efetivas := 0;
    anomes := adoDataSet1.FieldByName('ANOMES').AsString;
    noturno := adoDataSet1.FieldByName('NOTURNO').AsString;
    adoDataSet1.First;
    while not adoDataSet1.eof do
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
        (ttrab = adoDataSet1.FieldByName('TRAB').AsString) do
      begin
        adofolhacalc.Insert;
        for j := 0 to adoDataSet1.Fields.Count - 1 do
        begin
          if (adofolhacalc.FieldDefs.indexof(adoDataSet1.Fields[j]
            .DisplayName) < 0) then
            continue;
          adofolhacalc.FieldByName(adoDataSet1.Fields[j].DisplayName).Value :=
            adoDataSet1.FieldByName(adoDataSet1.Fields[j].DisplayName).Value;
        end;
        adofolhacalc.FieldByName('DIAS_ADC').AsFloat :=
          adoDataSet1.FieldByName('AD1').AsFloat + adoDataSet1.FieldByName
          ('AD2').AsFloat + adoDataSet1.FieldByName('AD3').AsFloat +
          adoDataSet1.FieldByName('AD4').AsFloat + adoDataSet1.FieldByName
          ('AD5').AsFloat + adoDataSet1.FieldByName('AD6').AsFloat +
          adoDataSet1.FieldByName('AD7').AsFloat;
        adofolhacalc.FieldByName('DIARIAS').AsFloat :=
          adoDataSet1.FieldByName('D1').AsFloat + adoDataSet1.FieldByName('D2')
          .AsFloat + adoDataSet1.FieldByName('D3').AsFloat +
          adoDataSet1.FieldByName('D4').AsFloat + adoDataSet1.FieldByName('D5')
          .AsFloat + adoDataSet1.FieldByName('D6').AsFloat +
          adoDataSet1.FieldByName('D7').AsFloat;
        adofolhacalc.FieldByName('EFETIVAS').AsFloat :=
          adoDataSet1.FieldByName('H1').AsFloat + adoDataSet1.FieldByName('H2')
          .AsFloat + adoDataSet1.FieldByName('H3').AsFloat +
          adoDataSet1.FieldByName('H4').AsFloat + adoDataSet1.FieldByName('H5')
          .AsFloat + adoDataSet1.FieldByName('H6').AsFloat +
          adoDataSet1.FieldByName('H7').AsFloat;
        adofolhacalc.FieldByName('HORAS50').AsFloat :=
          adoDataSet1.FieldByName('HX1').AsFloat + adoDataSet1.FieldByName
          ('HX2').AsFloat + adoDataSet1.FieldByName('HX3').AsFloat +
          adoDataSet1.FieldByName('HX4').AsFloat + adoDataSet1.FieldByName
          ('HX5').AsFloat + adoDataSet1.FieldByName('HX6').AsFloat +
          adoDataSet1.FieldByName('HX7').AsFloat;
        adofolhacalc.FieldByName('HORASFE').AsFloat :=
          adoDataSet1.FieldByName('FE1').AsFloat + adoDataSet1.FieldByName
          ('FE2').AsFloat + adoDataSet1.FieldByName('FE3').AsFloat +
          adoDataSet1.FieldByName('FE4').AsFloat + adoDataSet1.FieldByName
          ('FE5').AsFloat + adoDataSet1.FieldByName('FE6').AsFloat +
          adoDataSet1.FieldByName('FE7').AsFloat;

        adcs := adcs + adofolhacalc.FieldByName('DIAS_ADC').AsFloat;
        diarias := diarias + adofolhacalc.FieldByName('DIARIAS').AsFloat;
        horasfe := horasfe + adofolhacalc.FieldByName('HORASFE').AsFloat;
        horas50 := horas50 + adofolhacalc.FieldByName('HORAS50').AsFloat;
        efetivas := efetivas + adofolhacalc.FieldByName('EFETIVAS').AsFloat;
        adofolhacalc.POst;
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
      adofolhacapa.POst;
    end;

  end;

  CalculeAtividade(adofolhacalc, adofolhacapa, oLista);

  //
  result := adofolhacalc;

end;

function TPesquisaPonto.SalariosAtividade_TThread(inicio, fim: TDateTime)
  : TadoDataSet;
var
  ListaStr: TStrings;
  i, j: Integer;
  oAdoRetorno: TAdoObjects;
  oThread: array of TAsyncAtividade;
  fim_loop: Boolean;
  adofolhacalcgeral, adofolhacapageral: TadoDataSet;
begin
  oLista := PegMeses(inicio, fim);
  ListaStr := TStringList.Create;
  ListaQuery := TList.Create;

  try
    for i := 0 to oLista.Count - 1 do
    begin
      ListaStr.Add(StrPegPontoAtividades(TobjMeses(oLista[i]).primeirodia,
        TobjMeses(oLista[i]).ultimodia));
      oAdoRetorno := TAdoObjects.Create;
      oAdoRetorno.adofolhacalc := TadoDataSet.Create(nil);
      oAdoRetorno.adofolhacapa := TadoDataSet.Create(nil);
      ListaQuery.Add(oAdoRetorno);

    end;
  except
    ShowMessage('Erro ao acessar Dados');
    exit;
  end;

  if ListaQuery.Count = 0 then
    exit;

  SetLength(oThread, oLista.Count);
  for i := 0 to oLista.Count - 1 do
  begin
    oThread[i] := TAsyncAtividade.Create(true, ListaStr[i], '',
      dmadofinan.UD_SERVER, dmadofinan.PATH_TRABALHO, TAdoObjects(ListaQuery[i])
      .adofolhacalc, TAdoObjects(ListaQuery[i]).adofolhacapa);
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
    Application.ProcessMessages;
  end;

  adofolhacalcgeral := TadoDataSet.Create(nil);
  adofolhacalcgeral.Clone(TAdoObjects(ListaQuery[0]).adofolhacalc);

  adofolhacapageral := TadoDataSet.Create(nil);
  adofolhacapageral.Clone(TAdoObjects(ListaQuery[0]).adofolhacapa);

  for i := 1 to ListaQuery.Count - 1 do
  begin
    with TAdoObjects(ListaQuery[i]) do
    begin
      adofolhacalc.First;
      while not adofolhacalc.eof do
      begin
        adofolhacalcgeral.Insert;
        for j := 0 to adofolhacalc.Fields.Count - 1 do
        begin
          if (adofolhacalcgeral.FieldDefs.indexof(adofolhacalc.Fields[j]
            .DisplayName) < 0) then
            continue;
          adofolhacalcgeral.FieldByName(adofolhacalc.Fields[j].DisplayName)
            .Value := adofolhacalc.FieldByName
            (adofolhacalc.Fields[j].DisplayName).Value;
        end;
        adofolhacalcgeral.POst;
        adofolhacalc.Next;
      end;
      adofolhacapa.First;
      while not adofolhacapa.eof do
      begin
        adofolhacapageral.Insert;
        for j := 0 to adofolhacapa.Fields.Count - 1 do
        begin
          if (adofolhacapageral.FieldDefs.indexof(adofolhacapa.Fields[j]
            .DisplayName) < 0) then
            continue;
          adofolhacapageral.FieldByName(adofolhacapa.Fields[j].DisplayName)
            .Value := adofolhacapa.FieldByName
            (adofolhacapa.Fields[j].DisplayName).Value;
        end;
        adofolhacapageral.POst;
        adofolhacapa.Next;
      end;
    end;
  end;

  CalculeAtividade(adofolhacalcgeral, adofolhacapageral, oLista);
  result := adofolhacalcgeral;


end;

function TPesquisaPonto.SalariosTrab(inicio, fim: TDateTime): TadoDataSet;
var
  i, j: Integer;
  dias: Integer;
  ListaDiasIniciais: TStrings;
  adofolhacalc: TadoDataSet;
  objSalario: TobjSalario;
  oLista, ListaQuery: TList;
  adodataset: TadoDataSet;
  ttrab, anomes: string;
  str: string;
  oPesqP: TPesquisaPonto;

  adoDataSet1: TadoDataSet;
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

  adofolhacalc := TadoDataSet.Create(nil);

  adofolhacalc.Clone(TadoDataSet(ListaQuery[0]));
  adofolhacalc.Recordset := nil;
  { with adoFolhaCalc.FieldDefs.AddFieldDef do
    begin
    Name := 'ANOMES';
    DataType := ftString;
    size := 6;
    end;
  }

  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'Salbase';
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
    Name := 'HORASEXTRA';
    DataType := ftBCD;
  end;

  with adofolhacalc.FieldDefs.AddFieldDef do
  begin
    Name := 'NOME';
    DataType := ftString;
    size := 45;
  end;

  adofolhacalc.CreateDataSet;
  for i := 0 to ListaQuery.Count - 1 do
  begin
    adoDataSet1 := TadoDataSet(ListaQuery[i]);
    while not adoDataSet1.eof do
    begin
      adofolhacalc.Insert;
      for j := 0 to adoDataSet1.Fields.Count - 1 do
      begin
        if (adofolhacalc.FieldDefs.indexof(adoDataSet1.Fields[j]
          .DisplayName) < 0) then
          continue;
        adofolhacalc.FieldByName(adoDataSet1.Fields[j].DisplayName).Value :=
          adoDataSet1.FieldByName(adoDataSet1.Fields[j].DisplayName).Value;
      end;
      if i < oLista.Count then
        adofolhacalc.FieldByName('ANOMES').AsString :=
          formatDateTime('yyyymm', TobjMeses(oLista[i]).ultimodia);
      adofolhacalc.FieldByName('DIAS_ADC').AsFloat :=
        adoDataSet1.FieldByName('AD1').AsFloat + adoDataSet1.FieldByName('AD2')
        .AsFloat + adoDataSet1.FieldByName('AD3').AsFloat +
        adoDataSet1.FieldByName('AD4').AsFloat + adoDataSet1.FieldByName('AD5')
        .AsFloat + adoDataSet1.FieldByName('AD6').AsFloat +
        adoDataSet1.FieldByName('AD7').AsFloat;

      adofolhacalc.POst;
      adoDataSet1.Next;
    end;
  end;

  adofolhacalc.SORT := 'ANOMES,TRAB';
  ttrab := '';
  anomes := '';
  while not adofolhacalc.eof do
  begin
    if ((FIncluiDemitidos = false) and
      (CLTCAD_Demi(adofolhacalc.FieldByName('TRAB').AsString) <> DAtaVazia) and
      (formatDateTime('yyyymm', CLTCAD_Demi(adofolhacalc.FieldByName('TRAB')
      .AsString)) <= adofolhacalc.FieldByName('ANOMES').AsString)) then
    begin
      adofolhacalc.delete;
      continue;
    end;
    if (anomes <> adofolhacalc.FieldByName('ANOMES').AsString) then
    begin
      for i := 0 to oLista.Count - 1 do
        if (TobjMeses(oLista[i]).anomes = adofolhacalc.FieldByName('ANOMES')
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

    if (ttrab + anomes) <> (adofolhacalc.FieldByName('TRAB').AsString +
      adofolhacalc.FieldByName('ANOMES').AsString) then
    begin
      objSalario := SalBaseCalc(adofolhacalc.FieldByName('TRAB').AsString,
        adofolhacalc.FieldByName('ANOMES').AsString, oLista, adocltreaj);
      ttrab := adofolhacalc.FieldByName('TRAB').AsString;
      anomes := adofolhacalc.FieldByName('ANOMES').AsString;
    end;
    adofolhacalc.Edit;
    adofolhacalc.FieldByName('NOME').AsString := CLTCadNome(ttrab);
    adofolhacalc.FieldByName('SALBASE').AsFloat := objSalario.salbase;
    adofolhacalc.FieldByName('DIAREAL').AsFloat := objSalario.diareal;

    adofolhacalc.FieldByName('DIAS').AsFloat :=
      ptRound((adofolhacalc.FieldByName('DIARIAS').AsFloat / 8), 2);
    if adofolhacalc.FieldByName('NOTURNO').AsString <> 'X' then
    begin
      adofolhacalc.FieldByName('VDIARIAS').AsFloat :=
        ptRound(((adofolhacalc.FieldByName('DIARIAS').AsFloat / 8) *
        objSalario.diareal), 2);
      if (adofolhacalc.FieldByName('DIAS_ADC').AsFloat <> 0) then
      begin
        adofolhacalc.FieldByName('VDIAS_ADC').AsFloat :=
          ptRound(((adofolhacalc.FieldByName('DIAS_ADC').AsFloat / 8) *
          objSalario.diareal), 2);
      end;
      adofolhacalc.FieldByName('VHORASFE').AsFloat :=
        Domingo_HExtra(adofolhacalc.FieldByName('HORASFE').AsFloat,
        objSalario.salbase);
      adofolhacalc.FieldByName('VHORAS50').AsFloat :=
        Normal_HExtra(adofolhacalc.FieldByName('HORAS50').AsFloat,
        objSalario.salbase);
      adofolhacalc.FieldByName('SALARIO').AsFloat :=
        adofolhacalc.FieldByName('VDIARIAS').AsFloat;
      adofolhacalc.FieldByName('HORASEXTRA').AsFloat :=
        adofolhacalc.FieldByName('VHORASFE').AsFloat + adofolhacalc.FieldByName
        ('VHORAS50').AsFloat;
    end
    else
    begin
      adofolhacalc.FieldByName('VDIARIASN').AsFloat :=
        ptRound(((adofolhacalc.FieldByName('DIARIAS').AsFloat / 8) *
        objSalario.diareal), 2);
      adofolhacalc.FieldByName('VHORASFEN').AsFloat :=
        Domingo_HExtra(adofolhacalc.FieldByName('HORASFE').AsFloat,
        objSalario.salbase);
      adofolhacalc.FieldByName('VHORAS50N').AsFloat :=
        Normal_HExtra(adofolhacalc.FieldByName('HORAS50').AsFloat,
        objSalario.salbase);
      adofolhacalc.FieldByName('VHORAS100N').AsFloat :=
        ptRound(((adofolhacalc.FieldByName('VDIARIASN').AsFloat +
        adofolhacalc.FieldByName('VHORASFEN').AsFloat + adofolhacalc.FieldByName
        ('VHORAS50N').AsFloat) * 0.25), 2);
      adofolhacalc.FieldByName('SALARIO').AsFloat :=
        adofolhacalc.FieldByName('VDIARIASN').AsFloat; // +
      adofolhacalc.FieldByName('HORASEXTRA').AsFloat :=
        adofolhacalc.FieldByName('VHORASFEN').AsFloat + adofolhacalc.FieldByName
        ('VHORAS50N').AsFloat + adofolhacalc.FieldByName('VHORAS100N').AsFloat;

    end;
    adofolhacalc.POst;
    adofolhacalc.Next;
  end;

  //
  result := adofolhacalc;

end;

function TPesquisaPonto.SalBaseCalc(ttrab: string; anomes: string;
  listadata: TList; adocltreaj: TadoDataSet): TobjSalario;
var
  fator, tperc_reaj: double;
  tsal, tperc_confianca, salmin_calc, residuo: double;
  SalMIn: double;
  dias: double;
  date_pesq: Tdate;
  i: Integer;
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
  i: Integer;
  str: string;
  dias: Integer;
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
    result := DEvolveQuery(str, dmadofinan.PATH_TRABALHO, '', result);

  except
    ShowMessage('Erro Pesquisa perido mes');
    result := nil;
  end;

end;

function TPesquisaPonto.StrPegPontoAtividades(inicio, fim: TDateTime): String;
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
    ShowMessage('Erro Pesquisa perido mes');
    result := '';
  end;

end;

{ TAsyncAtividade }

constructor TAsyncAtividade.Create(const CreateSuspended: Boolean;
  const Sqlstr, SERVIDOR_IP: string; UD_SERVER: String;
  const PATH_BASICO: string; var oAdoFolhaCalc, oAdoFolhaCapa: TadoDataSet);
begin

  fsqlstr := Sqlstr;
  FSERVIDOR_IP := SERVIDOR_IP;
  FPATH_BASICO := PATH_BASICO;
  FUD_SERVER := UD_SERVER;
  // FreeOnTerminate := true;

  adofolhacalc := oAdoFolhaCalc;
  adofolhacapa := oAdoFolhaCapa;
  // SqlConnection1 := oSqlConnection;
  // Foarray := TJsonArray.create;
  // := false;
  inherited Create(CreateSuspended);

end;

procedure TAsyncAtividade.DoHandleException;
begin
  // Cancel the mouse capture
  fim_Thread := true;
  ShowMessage('Acabei Thread');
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
  ShowMessage('Acabei Thread');
end;

procedure TAsyncAtividade.Execute;
begin
  FException := nil;
  { Synchronize(
    procedure
    begin
    ShowMessage('Inicio')

    end);
  }
  CoInitialize(nil);
  try
    try
      fim_Thread := false;
      try

        LeiaDados;

        { Synchronize(
          procedure
          begin
          ShowMessage('Leia Dados')

          end); }

        PrepareDadosBrutos;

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

procedure TAsyncAtividade.LeiaDados;
var
  ConnStr: WideString;
  // ojson: ClassAdoParse;
  diretorio: string;
begin
  diretorio := FUD_SERVER + FPATH_BASICO;
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  adoDataSet1 := TadoDataSet.Create(nil); // CoRecordSet.Create;
  // AdoDataSet1.Connection := AdoConnection1;
  adoDataSet1.ConnectionString := ConnStr;
  adoDataSet1.CommandType := CmdText;
  adoDataSet1.CommandText := fsqlstr;
  adoDataSet1.CursorLocation := clUseClient;
  adoDataSet1.Active := true;

  { ojson := ClassAdoParse.Create;
    result := ojson.AdoDataSettoJson(ADODataSet1);

    ADODataSet1.Active := false;
    ADOConnection1.Connected := false;
    ADODataSet1.Destroy;
    ojson.Free;
  }
end;

procedure TAsyncAtividade.OnTerminate(Sender: TObject);
begin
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
    Name := 'NOME';
    DataType := ftString;
    size := 45;
  end;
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
  while not adoDataSet1.eof do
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
      (ttrab = adoDataSet1.FieldByName('TRAB').AsString) do
    begin
      adofolhacalc.Insert;
      for j := 0 to adoDataSet1.Fields.Count - 1 do
      begin
        if (adofolhacalc.FieldDefs.indexof(adoDataSet1.Fields[j]
          .DisplayName) < 0) then
          continue;
        adofolhacalc.FieldByName(adoDataSet1.Fields[j].DisplayName).Value :=
          adoDataSet1.FieldByName(adoDataSet1.Fields[j].DisplayName).Value;
      end;
      adofolhacalc.FieldByName('DIAS_ADC').AsFloat :=
        adoDataSet1.FieldByName('AD1').AsFloat + adoDataSet1.FieldByName('AD2')
        .AsFloat + adoDataSet1.FieldByName('AD3').AsFloat +
        adoDataSet1.FieldByName('AD4').AsFloat + adoDataSet1.FieldByName('AD5')
        .AsFloat + adoDataSet1.FieldByName('AD6').AsFloat +
        adoDataSet1.FieldByName('AD7').AsFloat;
      adofolhacalc.FieldByName('DIARIAS').AsFloat :=
        adoDataSet1.FieldByName('D1').AsFloat + adoDataSet1.FieldByName('D2')
        .AsFloat + adoDataSet1.FieldByName('D3').AsFloat +
        adoDataSet1.FieldByName('D4').AsFloat + adoDataSet1.FieldByName('D5')
        .AsFloat + adoDataSet1.FieldByName('D6').AsFloat +
        adoDataSet1.FieldByName('D7').AsFloat;
      adofolhacalc.FieldByName('EFETIVAS').AsFloat :=
        adoDataSet1.FieldByName('H1').AsFloat + adoDataSet1.FieldByName('H2')
        .AsFloat + adoDataSet1.FieldByName('H3').AsFloat +
        adoDataSet1.FieldByName('H4').AsFloat + adoDataSet1.FieldByName('H5')
        .AsFloat + adoDataSet1.FieldByName('H6').AsFloat +
        adoDataSet1.FieldByName('H7').AsFloat;
      adofolhacalc.FieldByName('HORAS50').AsFloat :=
        adoDataSet1.FieldByName('HX1').AsFloat + adoDataSet1.FieldByName('HX2')
        .AsFloat + adoDataSet1.FieldByName('HX3').AsFloat +
        adoDataSet1.FieldByName('HX4').AsFloat + adoDataSet1.FieldByName('HX5')
        .AsFloat + adoDataSet1.FieldByName('HX6').AsFloat +
        adoDataSet1.FieldByName('HX7').AsFloat;
      adofolhacalc.FieldByName('HORASFE').AsFloat :=
        adoDataSet1.FieldByName('FE1').AsFloat + adoDataSet1.FieldByName('FE2')
        .AsFloat + adoDataSet1.FieldByName('FE3').AsFloat +
        adoDataSet1.FieldByName('FE4').AsFloat + adoDataSet1.FieldByName('FE5')
        .AsFloat + adoDataSet1.FieldByName('FE6').AsFloat +
        adoDataSet1.FieldByName('FE7').AsFloat;

      adcs := adcs + adofolhacalc.FieldByName('DIAS_ADC').AsFloat;
      diarias := diarias + adofolhacalc.FieldByName('DIARIAS').AsFloat;
      horasfe := horasfe + adofolhacalc.FieldByName('HORASFE').AsFloat;
      horas50 := horas50 + adofolhacalc.FieldByName('HORAS50').AsFloat;
      efetivas := efetivas + adofolhacalc.FieldByName('EFETIVAS').AsFloat;
      adofolhacalc.POst;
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
    adofolhacapa.POst;
  end;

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
