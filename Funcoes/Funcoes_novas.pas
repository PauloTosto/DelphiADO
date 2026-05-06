unit Funcoes_novas;


interface

uses
   Windows,  Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, DBCtrls, DB,  AdoDB,  ExtCtrls, variants, funcoes_server,funcoes_conversao; //idade(

type

  TPlantio = Class(Tobject)
     Quant : double;
     Novos : double;
     Maduros : Double;
     NomeVariedade  : string;
   end;
   PTPlantio = ^Tplantio;

TAreaRetocada  = class(TWinControl)
   QrArea    : TAdoDataSet;
   QrPlantas : TAdoDataSet;
  public
    areareal : double;
    areaestimada : double;
    Plantas      : double;
    PlantasNovas : double;


    produto : string;
    cultura : string;
    quadra : string;
    Centro : string;
    Setor : string;
    dataPesquisa : TdateTime;
    oListaPlantio : TStrings;
    constructor Create(AOwner: TComponent);override;
    destructor Destroy; override;
    function AtualizeDados:boolean;
    function PegPLantio(tqua:string):TStrings;
end;

implementation
uses u_dmadofinan;

constructor TAreaRetocada.Create(AOwner: TComponent);
var
str : string;
begin
 inherited Create(AOwner);
 qrArea :=  TAdoDataSet.Create(self);
  qrarea := DevolveQuery('SELECT QUA,HA,AIR,CENT FROM AREAS',dmadofinan.PATH_TRABALHO,'',qrarea);

 qrPlantas :=  TAdoDataSet.Create(self);

 str := 'SELECT QUA,plantio.CULTURA,PLANTIO.VARIEDADE,QUANT,TIPOMOV,DATA_PLANT,varied.inicio_pro FROM PLANTIO, '+
       ' VARIED where (plantio.cultura = varied.cultura) and (plantio.variedade = varied.cod) '+
      ' order by QUA,plantio.CULTURA,PLANTIO.VARIEDADE ';
 QrPlantas := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',QrPlantas);
  areareal := 0;
  areaestimada := 0;
  produto := '';
  cultura := '  1';
  quadra :='';
  Centro :='';
  Setor :='';
  dataPesquisa := Date();
end;


destructor TAreaRetocada.Destroy;
begin
  // liberar objetos criados
 //qrArea.active := false;
 qrArea.Destroy;
 //qrplantas.active := false;
 qrPlantas.Destroy;
 inherited Destroy;
end;


function TAreaRetocada.AtualizeDados:boolean;
var
i,j : integer;
oList :  TStringList;
consorcio : boolean;
str : string;
begin
result := false;
if quadra = '' then exit;
if produto = '' then exit;
areaestimada := 0;
areareal := 0;
PLantas := 0;
PlantasNovas := 0;
try
 qrArea.Filter := '(QUA = '''+Quadra+''')';
  qrArea.Filtered := true;
  with QrArea do
  begin
     if RecordCount > 0 then
        areareal :=(( FieldByName('HA').asFloat * 10000) + (FieldByName('AIR').asFloat * 100) + FieldByName('CENT').asFloat ) / 10000;
    // active := false;
     oListaPlantio := PegPLantio(quadra);
   // Procedimento para recalcular area;
     Plantas      := 0;
     PlantasNovas := 0;

     for i := 0 to oListaPLantio.Count - 1 do
     begin
         if (cultura = oListaPLantio.Strings[i]) then
         begin
              oList := TStringlist(oListaPLantio.Objects[i]);
              for j := 0 to oList.Count - 1 do
              begin
                   with oList.Objects[j] as TPLantio do
                   begin
                        Plantas      := Plantas + QUANT;
                        PlantasNovas := PlantasNovas + NOVOS;
                   end;
              end;
              break;
         end;
     end;
     consorcio := false;
     if oListaPlantio.Count > 1 then
     begin
       for i := 0 to oListaPLantio.Count - 1 do
       begin
          if (cultura = '  1') and (oListaPLantio.Strings[i] = '  5') then
          begin
             consorcio := true;
             break;
          end;
       end;


     end;

     for i := 0 to oListaPLantio.Count - 1 do
     begin
         oList := TStringlist(oListaPLantio.Objects[i]);
         for j := 0 to oList.Count - 1 do
         begin
             with oList.Objects[j] as TPLantio do
             begin
                 Free;
             end;
         end;
         oList.Free;
     end;
     oListaPLantio.Free;

     if Consorcio then
     begin
        AreaEstimada := PtRound(PLantas / 850,4);
        if areaestimada > areareal then
           areaestimada := 0;
     end;

  end;
finally
   result := true;
end;

end;


function TAreaRetocada.PegPLantio(tqua:string):TStrings;
var
ind, indvar : integer;
objPlantio : TPlantio;
oList : TStrings;


begin

result := TStringList.Create;
with QrPLANTAS do
begin
     Filter := 'QUA = '''+ Quadra + '''';
     Filtered := true;
     first;
     while not eof do
     begin

       if trim(fieldbyname('CULTURA').asString) = ''  then
       begin
          next;
          continue;
       end;
       ind := result.IndexOf(fieldbyname('CULTURA').asString);
       if ind = -1 then
       begin
          result.AddObject(fieldbyname('CULTURA').asString,TStringList.Create);
          ind := result.Count - 1;
       end;
       oList := TStringList((result as TStringList).Objects[ind]);
       indvar := oList.IndexOf(FieldByName('VARIEDADE').asString);
       if indVar = -1 then
       begin
          objPLantio := TPLantio.Create;
          with objPlantio do begin
            Quant := 0;
            Novos := 0;
            Maduros := 0;
            NomeVariedade  :=  FieldByName('VARIEDADE').asString;
          end;
          oList.AddObject(FieldByName('VARIEDADE').asString,objPLantio);
          indVar := oList.IndexOf(FieldByName('VARIEDADE').asString);

       end;
       with oList.objects[indvar] as TPLantio do
       begin
         if fieldByName('TipoMov').asString = 'E' then
         begin
            if (Idade(FieldbyName('DATA_PLANT').asDateTime,DataPesquisa) < fieldbyName('INICIO_PRO').asInteger) then
               NOVOS := NOVOS + FieldbyName('QUANT').asFloat
            else
               MADUROS := MADUROS + FieldbyName('QUANT').asFloat;

              QUANT := QUANT + FieldbyName('QUANT').asFloat;

         end
         else
            if fieldByName('TipoMov').asString = 'S' then
            begin
               if (Idade(FieldbyName('DATA_PLANT').asDateTime,DataPesquisa) < fieldbyName('INICIO_PRO').asInteger) then
                   NOVOS := NOVOS + FieldbyName('QUANT').asFloat
               else
                   MADUROS := MADUROS + FieldbyName('QUANT').asFloat;


                QUANT := QUANT - FieldbyName('QUANT').asFloat;

            end;
       end;
       result.Objects[ind] := oList;
       next;
     end;
end;



end;





end.
