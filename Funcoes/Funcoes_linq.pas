unit Funcoes_linq;

interface

uses adodb, SysUtils, DB, funcoes_server, Dialogs, windows, funcoes_uti,
  vcl.Controls, oledb, Classes;

type

  TLinq = class(TObject)
    public
      Destino: TAdoDataSet;
      oRigem: TAdoDataSet;
      CamposGroup: TStrings; //serao a base para o agrupamento
      Agregados: TStrings;   // campos agragados c/ mesmo nome da Origem
     // CamposExtra : TList;  // Lista com fields (nome
      Condicao: string;
      Ordem: string;
      constructor create;
      function Groupby(): Boolean;

  end;

implementation

{ oLinq }

constructor TLinq.create;
begin
  CamposGroup := TStringList.create;
  Agregados := TStringList.create;

end;

function TLinq.Groupby: Boolean;
var
  i, z,g: integer;
  igualdade: Boolean;
  tcampo : string;
  nomeAgregados,alias : TStrings;
begin
  nomeAgregados := TStringList.Create;
  Alias := TStringList.Create;
  for i := 0 to Agregados.Count - 1 do
    begin
       tcampo := Agregados[i];
       z := POs('SUM(',uppercase(tcampo));
       tcampo := copy(tcampo,z+4);
       z := POs(')',uppercase(tcampo));
       NomeAgregados.Add(uppercase(copy(tcampo,1,z-1)));
       z := POs(' AS ',uppercase(tcampo));
       if (z = 0) then
           Alias.Add(NomeAgregados[NomeAgregados.Count-1])
       else
          alias.Add(trim(uppercase(copy(tcampo,z+4))));
    end;
 // Destino := TAdoDataSet.create(nil);
  Destino.Recordset := nil;
 // Destino.Fields.Clear;

  for i := 0 to oRigem.FieldDefs.Count - 1 do
    begin
      z := CamposGroup.IndexOf(Uppercase(oRigem.FieldDefs[i].Name));
      if (z <> -1) then
        begin
          with Destino.FieldDefs do
            begin
              Add(oRigem.FieldDefs[i].Name, oRigem.FieldDefs[i].DataType,
                oRigem.FieldDefs[i].Size, false);
              Continue;
            end;
        end;
        g := nomeAgregados.IndexOf(Uppercase(oRigem.FieldDefs[i].Name));
        if (g <> -1)  then
        begin
          with Destino.FieldDefs do
            begin
              Add(Alias[g], oRigem.FieldDefs[i].DataType,
                oRigem.FieldDefs[i].Size, false);
              Continue;
            end;
        end;


    end;

  Destino.CreateDataSet;

  oRigem.Filter := Condicao;
  oRigem.Sort := '';
  for i := 0 to CamposGroup.Count - 1 do
    begin
      oRigem.Sort := oRigem.Sort + CamposGroup[i];
      if (i <> (CamposGroup.Count - 1)) then
        oRigem.Sort := oRigem.Sort  + ',';
    end;
  if trim(oRigem.Filter) <> '' then
     oRigem.Filtered := true
  else
    oRigem.Filtered := false;
  with oRigem do
    begin
      while not eof do
        begin
          Destino.Insert;

          for i := 0 to CamposGroup.Count - 1 do
            Destino.FieldbyName(CamposGroup[i]).Value :=
              FieldbyName(CamposGroup[i]).Value;

          igualdade := true;
          while not eof and igualdade do
            begin
              for z := 0 to NomeAgregados.Count - 1 do
                begin

                  Destino.FieldbyName(Alias[z]).AsFloat :=
                    Destino.FieldbyName(Alias[z]).AsFloat +
                    FieldbyName(NomeAgregados[z]).AsFloat;
                end;

              Next;

              for i := 0 to CamposGroup.Count - 1 do
               begin
                  if Destino.FieldbyName(CamposGroup[i]).Value <>
                   FieldbyName(CamposGroup[i]).Value then
                   igualdade := false;
               end;
            end;
          Destino.Post;
        end;
    end;

  oRigem.filter := '';
  oRigem.Filtered := false;
  nomeAgregados.Free;
  Alias.Free;

end;

end.
