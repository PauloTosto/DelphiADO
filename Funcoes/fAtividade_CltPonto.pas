unit fAtividade_CltPonto;

interface
uses db,adodb,funcoes_trab_cliente,Classes,Sysutils,funcoes;

type
 TDiaCodigoExt = Class(TOBJECT)
    // VetCod: array of string;
    Diarias: currency;
    Horas_Extra: currency;
    DiariasN: currency;
    Horas_ExtraN: currency;

    Diarias_ADC: currency;
    GRATIF_ADC: currency;
    Horas50: double;
    Horas100: double;
    HorasFe: double;
    Horas50N: double;
    HorasFeN: double;

    Horas_Efetivas: double;
    Quant: double;
    VlrDiaria: double;
    ok: string;
    FI: integer;
    Doenca: integer;
    FE: integer;
    Inicio,Fim :Tdate;
  end;


function RetornePonto(DataSet: TDataSet;ListaCodigo:TStrings): TDiaCodigoExt;

implementation

function RetornePonto(DataSet: TDataSet;ListaCodigo:TStrings): TDiaCodigoExt;

var
  i, j, ind_tab: integer;
  campo: string;
  oCodigo: TCLTCodigo;
  DiaCodigo: TDiaCodigoExt;
  vet_sabado: TStrings;
  oPonto_IndDomingo: integer;
  dataSemana : Tdate;
begin
  oPonto_IndDomingo := 4;
  vet_sabado := TStringList.Create;
  for i := 1 to 4 do
    vet_sabado.Add(' ' + inttostr(i));
  for i := 1 to 9 do
    vet_sabado.Add('.' + inttostr(i));

  DiaCodigo := TDiaCodigoExt.Create;
  DiaCodigo.Inicio := 0;
  DiaCodigo.Fim := 0;
  DataSemana := DataSet.FieldByName('DATA').AsDateTime;
  with DataSet do
    for j := 1 to 7 do
      begin
        campo := 'DIA' + trim(inttostr(j));
        if trim(fieldbyname(campo).asString) = '' then
          continue;
        ind_tab := ListaCodigo.IndexOf(fieldbyname(campo).asString);
        if ind_tab = -1 then
          begin
            continue;
          end;
        oCodigo := TCLTCodigo(ListaCodigo.Objects[ind_tab]);
        if oCodigo.INDCod = 'FI' then
          begin
            DiaCodigo.FI := DiaCodigo.FI + 1;
          end;
        if trim(oCodigo.INDCod) = 'A' then
          begin
            DiaCodigo.Doenca := DiaCodigo.Doenca + 1;
          end;
        if oCodigo.INDCod = 'FE' then
          begin
            DiaCodigo.FE := DiaCodigo.FE + 1;
           end;

        // horario normal

        if oCodigo.Diarias > 0 then
          begin

            if ((oPonto_IndDomingo - 1) = j) and
              (vet_sabado.IndexOf(oCodigo.INDCod) <> -1) and
              (not SegundoDSRAtivo(dataSemana + (j - 1))) then // EC 141/2026
              begin
                DiaCodigo.Diarias := DiaCodigo.Diarias + (oCodigo.Diarias * 2);
                if (fieldbyname('NOTURNO').asString = 'X') then
                  begin
                    DiaCodigo.DiariasN := DiaCodigo.DiariasN +
                      (oCodigo.Diarias * 2);

                  end;
              end
            else
              begin
                DiaCodigo.Diarias := DiaCodigo.Diarias + oCodigo.Diarias;
                if (fieldbyname('NOTURNO').asString = 'X') then
                  begin
                    DiaCodigo.DiariasN := DiaCodigo.DiariasN + oCodigo.Diarias;
                  end;
              end;

          end;

        if oCodigo.HorasFe > 0 then
          begin
            DiaCodigo.HorasFe := DiaCodigo.HorasFe + oCodigo.HorasFe;
            if (trim(fieldbyname('NOTURNO').asString) = 'X') then
              begin
                DiaCodigo.HorasFeN := DiaCodigo.HorasFeN + oCodigo.HorasFe;
              end;
          end;

        if oCodigo.Horas50 > 0 then
          begin
            DiaCodigo.Horas50 := DiaCodigo.Horas50 + oCodigo.Horas50;
            if (trim(fieldbyname('NOTURNO').asString) = 'X') then
              begin
                DiaCodigo.Horas50N := DiaCodigo.Horas50N + oCodigo.Horas50;
              end;
          end;

        if oCodigo.Horas_Efetivas > 0 then
          begin
            if  (DiaCodigo.Inicio = 0) then
                DiaCodigo.Inicio := dataSemana + (j-1);
            if  DiaCodigo.Fim < dataSemana + (j-1) then
                DiaCodigo.Fim := dataSemana + (j-1);


            if ((oPonto_IndDomingo - 1) = j) and (trim(oCodigo.INDCod) = 'X')
              and (not SegundoDSRAtivo(dataSemana + (j - 1))) // EC 141/2026
            then
              begin
                DiaCodigo.Horas_Efetivas := DiaCodigo.Horas_Efetivas +
                  (oCodigo.Horas_Efetivas / 2);
              end
            else
              begin
                DiaCodigo.Horas_Efetivas := DiaCodigo.Horas_Efetivas +
                  oCodigo.Horas_Efetivas;
              end;
          end;

      end;
  result := DiaCodigo;
end;




end.
