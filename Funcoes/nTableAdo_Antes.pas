unit nTableAdo;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Db, DBTables, DBGrids, funcoes_obj, comctrls,dbFuncoes,ADODB,OleDB,AdoInt; //, funcoes_edite;




type






  TAdoFiltroEspecial = class(TComponent)
  public
    oTable : TADODataSet;
    Detalhe : Boolean;
    Campos : TStringCampos;
    DbGrid : TDBGRID;
//    objEdite : TArmeEdicao;
    sbTotal : TStatusBar;
    sbTotalGeral : TStatusBar;
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    procedure ConfigureDBGrid; // deverá ser  o método de uma classe nova do TDBGrid
    Procedure ColocaTotal;
      { Public declarations }
  published
//    function PegPonteiro(oTable:TAdoTable1;GetMode: TGetMode; CbookMark:LongInt):Boolean;
    { Published declarations }
  end;



implementation


{ TAdoFiltroEspecial }

procedure TAdoFiltroEspecial.ColocaTotal;
var
i : integer;
begin
if (otable <> nil) and oTable.ControlsDisabled then
   exit;
if (sbTotal = nil) then exit;

sbTotal.Top := DBGrid.Top + DBGrid.Height + 2;
sbTotal.Left := 14 + DBGrid.Left;
{if sbTotal.Visible = false then
   sbTotal.Visible := true;}
for i := 0 to Campos.Count - 1 do
    if Campos.Soma[i] then
    begin
       if (i < sbTotal.Panels.Count) then
       begin
         sbTotal.Panels[i].text := trim(floattostrf(Campos.Total[i],ffnumber,12,2));
         if sbTotalGeral <> nil then
            sbTotalGeral.Panels[i].text := trim(floattostrf(Campos.TotalGeral[i],ffnumber,12,2));
       end;

    end;
end;





procedure TAdoFiltroEspecial.ConfigureDBGrid;
var
i, ind : integer;
begin

DBGrid.Columns.Clear;
for i:= 0 to Campos.Count - 1 do
begin
  DBGrid.Columns.Add;
  DBGrid.Columns[i].FieldName := Campos[i];
  DBGrid.Columns[i].Title.Caption := Campos.Cabecalho[i];
  if (DBGrid.Columns[i].Field = nil) then continue;
  if TCampo(Campos.Objects[i]).tamanho > 0 then
     DBGrid.Columns[i].Field.DisplayWidth := Campos.tamanho[i];
  if (DBGrid.Columns[i].Field.DataType in [ftfloat]) or (DBGrid.Columns[i].Field.DataType in [ftbcd]) then
  begin
     TBCDField(DBGrid.Columns[i].Field).EditFormat    := '#,###,##0.00';
     TBCDField(DBGrid.Columns[i].Field).DisplayFormat := '#,###,##0.00';
  end;

end;

DBGrid.width := 14 + 14;
if sbTotal <> nil then
begin
   sbTotal.Width := 0; //14;
   sbTotal.Panels.Clear;
end;

for i:=0 to DBGrid.Columns.Count - 1 do
begin
   if DBGrid.Columns[i].Visible then
   begin
      DBGrid.width := DBGrid.width + DBGrid.Columns[i].Width+2;
      if sbTotal <> nil then
      begin
         sbTotal.Panels.Add;
         sbTotal.Panels.Items[sbTotal.Panels.Count-1].Width := DBGrid.Columns[i].Width;
         sbTotal.Width := sbTotal.Width + DBGrid.Columns[i].Width;
         ind :=  Campos.IndexOf(DBGrid.Columns[i].FieldName);
         if ind <> -1 then
            if Campos.Soma[ind] then
            begin
               sbTotal.Panels.Items[sbTotal.Panels.Count-1].Bevel  := pbLowered;
               sbTotal.Panels.Items[sbTotal.Panels.Count-1].Alignment := taRightJustify;
            end
            else
              sbTotal.Panels.Items[sbTotal.Panels.Count-1].Bevel := pbNone;
      end;
   end;
end;
if sbTotal <> nil  then
begin
  sbTotal.Top := DBGrid.Top + DBGrid.Height + 2;
  sbTotal.Left := 14 + DBGrid.Left;
end;

if sbTotalGeral <> nil then
begin
  sbTotalGeral.Width := 0; //14;
  for i:=0 to DBGrid.Columns.Count - 1 do
  begin
    if DBGrid.Columns[i].Visible then
    begin
      sbTotalGeral.Panels.Add;
      sbTotalGeral.Panels.Items[sbTotalGeral.Panels.Count-1].Width := DBGrid.Columns[i].Width;
      sbTotalGeral.Width := sbTotalGeral.Width + DBGrid.Columns[i].Width;
      ind :=  Campos.IndexOf(DBGrid.Columns[i].FieldName);
      if ind <> -1 then
         if Campos.Soma[ind] then
         begin
            sbTotalGeral.Panels.Items[sbTotalGeral.Panels.Count-1].Bevel  := pbLowered;
            sbTotalGeral.Panels.Items[sbTotalGeral.Panels.Count-1].Alignment := taRightJustify;
         end
         else
           sbTotalGeral.Panels.Items[sbTotalGeral.Panels.Count-1].Bevel := pbNone;
    end;
  end;
  sbTotalGeral.Top := sbTotal.Top + sbTotal.Height + 4;
  sbTotalGeral.Left := sbTotal.Left;


end;

end;

constructor TAdoFiltroEspecial.Create(AOwner: TComponent);
begin
  Campos := TStringCampos.Create;
  Detalhe := False;
  sbTotalGeral := nil;
end;

destructor TAdoFiltroEspecial.Destroy;
begin

  inherited;
end;

end.
