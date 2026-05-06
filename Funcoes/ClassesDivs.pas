unit ClassesDivs;

interface
uses  Windows,  Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  ExtCtrls,   ADODB, Grids, Dialogs,funcoes_server,funcoes_conversao;
type
  Tcacau_Dolar = Class
  private
   otable : TAdoDataSet;
   indCacau : double;
   indDolar : double;
   dataref  : TdateTime;
   public
      constructor Create;
      destructor Destroy;
      procedure Cacau_Dolar(data : Tdatetime);
      Function Cacau : double;
      Function Dolar : double;
      Function Data : Tdatetime;
      Function ValoremCacau(vlrreal:double) : double;
      Function ValoremDolar(vlrreal:double) : double;
  end;


implementation
uses U_dmAdoFinan;



{ Tcacau_Dolar }

function Tcacau_Dolar.Cacau: double;
begin
  result := indcacau;
end;

procedure Tcacau_Dolar.Cacau_Dolar(data: Tdatetime);
begin
  indcacau := 0;
  indDolar := 0;
  with otable do
  begin
    First;
    while (FieldbyName('DATA').AsDateTime <= data) and (not Eof) do
    begin
      indcacau := FieldbyName('CACAU').asFloat;
      indDolar := FieldbyName('DOLAR').asFloat;
      dataref := FieldbyName('DATA').AsDateTime;
      Next;
    end;
    {FieldbyName('DATA').AsDateTime := data;
    GotoNearest;
    while eof and not bof do
       Prior;
    if (formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime) > formatDateTime('yyyymm',Data) ) then
      while not bof  and (formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime) > formatDateTime('yyyymm',Data) ) do
          Prior;
    if Bof then
       ShowMessage('Informe Indice')
    else
    begin
      indcacau := FieldbyName('CACAU').asFloat;
      indDolar := FieldbyName('DOLAR').asFloat;
      dataref := data;
    end; }
  end;
end;

constructor Tcacau_Dolar.Create;
begin
   inherited create;
   indcacau := 0;
   indDolar := 0;
   oTable := TadoDataSet.Create(nil);
   oTable := DevolveQuery('SELECT * From Indices',dmadofinan.PATH_TRABALHO,'',oTable);
  { with otable do
   begin
       indexname := 'IND1';
       if active = false then active :=true;
       IndexDefs.Update;
   end;
   }
end;

function Tcacau_Dolar.Data: Tdatetime;
begin
  result := Dataref;
end;

destructor Tcacau_Dolar.Destroy;
begin
//   otable.Destroy;
   inherited Destroy;

end;

function Tcacau_Dolar.Dolar: double;
begin
result := indDolar;
end;

function Tcacau_Dolar.ValoremCacau(vlrreal: double): double;
begin
if indcacau <> 0 then
    result := ptRound(vlrreal/indcacau,2)
 else
    result := 0;
end;

function Tcacau_Dolar.ValoremDolar(vlrreal: double): double;
begin
   if indDolar <> 0 then
    result := ptRound(vlrreal/indDolar,2)
 else
    result := 0;

end;

end.
