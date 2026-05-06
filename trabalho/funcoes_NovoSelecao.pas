unit funcoes_NovoSelecao;

interface

uses
 Windows,  Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, DBCtrls, DB, Grids,  DBTables,  ExtCtrls, funcoes,
   nTableAdo,fPadraoOk,u_dmadotrab;


type
TListaNovos = class(TComponent)
  SgDados : TStringGrid;
  Form : TForm;
  oWinControl : TwinControl;
  public
   campos : TStrings;
   cabecalhos : TStrings;
   BuscaAuto :  Boolean;
   Edit :  TEdit;
   EditParent : TWinControl;
   constructor Create(AOwner : TComponent);
   destructor Destroy; override;
   function PegDadoFiltro(oFiltro:TAdoFiltroEspecial):TList;
end;




implementation
constructor TListaNovos.Create(AOwner : TComponent);
begin
  inherited Create(AOwner);
  oWinControl := AOwner as TwinCOntrol;
  campos := TStringList.Create;
  cabecalhos := TStringList.Create;
  BuscaAuto := false;
end;


destructor TListaNovos.Destroy;
begin
  Campos.Destroy;
  Cabecalhos.destroy;
  if Edit <> nil then
     Edit.Visible := false;
  inherited;
end;




Function TListaNovos.PegDadoFiltro(oFiltro:TAdoFiltroEspecial):TList;
var

mselecao : TGridRect;
tRecno : LongInt;
ent_sai, i , ind1, colunas,linhas: integer;
Inicio : TPoint;
velhocursor : TCursor;
oreg : TRegAssoc;
begin
   if BuscaAuto  then
      EditParent := Edit.Parent;

   result := TList.Create;
   result.Clear;
   if oFiltro.oTable.Eof then exit;

   with oFiltro do
   begin
     if oTable.active = false then oTable.active := true;
     oTable.First;
  end;

   inicio := oWinControl.ClientOrigin; // o parent é tabshet


   Application.CreateForm(TFrmPadraoOk,Form);
   with Form do
   begin
      if cabecalhos.Count > 0 then
      Caption := cabecalhos[0];
      Align := alnone;
      ClientWidth := 500;
      ClientHeight := 450;
      Left := inicio.x + 50;
      Top  := inicio.y+ 50;
   end;

   sgDados := TStringGrid.create(self);
   sgDados.pArent := Form;
   with sgDados do
   begin
     for ind1 := 0 to RowCount - 1 do
         Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
          Cols[ind1].Clear;

    ColCount := campos.Count + 1;  // data ,doc, titular, debitoR$,Credito$, Saldo, Histo,Lanccont
  // ponto.x := 6;
    RowCount := oFiltro.oTable.RecordCount;
    if RowCOunt < 2 then rowcount := 2;
    FixedRows := 1;
    FixedCols := 1;
      // tam da coluna fixa
    ColWidths[0] := 10;
      // Montagem do cabecário de 2 linhas
      // ind2
    Colunas := 1;
    linhas  := 0;
    width := 16;
    with oFiltro.oTable do
    begin
        first;
        for i := 0 to campos.Count - 1 do
        begin
          if ((i + 1) < cabecalhos.Count) then Cells[colunas,linhas] :=  Cabecalhos[i+1];

          ColWidths[colunas] := (FindField(campos[i]).displaywidth * 8);
          if colwidths[colunas] < (Length(Cells[colunas,linhas])*8) then
             colwidths[colunas] := (Length(Cells[colunas,linhas])*8);
          sgDados.width := sgDados.width + ColWidths[colunas] + 6;
          INC(Colunas,1);
        end;
    end;

    linhas  := FixedRows;
    colunas := FixedCols;
    with oFiltro.oTable do
    begin
        first;
        while not eof do
        begin
          if (RowCount-1) < linhas then RowCount := Linhas + 1 ;
           for i := 0 to campos.Count - 1 do
           begin
             if (FindField(campos[i]).Datatype in [ftFloat]) then
                Cells[i+1,linhas] :=
                Completestring(Canvas,floattostrf(fieldbyname(Campos[i]).asFloat,ffnumber,12,2)
                                   ,ColWidths[i+1],false)
             else
                Cells[i+1,linhas] := fieldbyname(Campos[i]).asString;
           end;
           oreg := TRegAssoc.Create;
           oreg.CODCAD := fieldbyname('CODCAD').asString;
           oreg.NOMECAD := fieldbyname('NOMECAD').asString;
           oreg.SETOR := fieldbyname('SETOR').asString;
           oreg.SALBASE := fieldbyname('SALBASE').AsFloat;
           oreg.ADMI := fieldbyname('ADMI').AsDateTime;
           oreg.ULT_ATUAL := fieldbyname('ULT_ATUAL').AsDateTime;
           Objects[1,linhas] := oreg;
           INC(linhas,1);
           next;
        end;
    end;
  end;
  with SGDados do
  begin
     if width > Form.ClientWidth then
        Form.ClientWidth := width + 30;
     if (width + 30 ) < Form.ClientWidth then
        Form.ClientWidth := width + 30;
     Height := Form.ClientHeight - 100;
     Align := alLeft;
     Left := 0;
     if BuscaAuto then
     begin
       Edit.Parent := Form;
       Edit.Visible := true;
       Edit.Text := '';
       Edit.Top := 5;
       Edit.Left := 10;
       top   := 30;
       Edit.TabOrder := 0;
       taborder := 1;
     end
     else
     begin
        top   := 10;
        taborder := 0;
     end;
     //Left :=  ((SGDADOS.parent.width - width) div 2) - 1;
  end;
  SgDados.Options := SgdADOS.Options + [goRangeSelect,goRowSelect] - [goEditing];

  if Form.ShowModal = mrOK then
  begin
     mSelecao := sgDados.Selection;  // linhas selecionadas
     with oFiltro.oTable do
     for i := 1 to sgDados.RowCount - 1 do
     begin
       if (mSelecao.Top > i) then      continue;
       if (mSelecao.Bottom < i) then   break;
       if sgDados.Objects[1,i] = nil then continue;
     //    GotoBookmark(TBookMark(sgDados.Objects[1,i])) ;

       result.Add(sgDados.Objects[1,i]);
       //result.Add(Pointer(recno));
     end;
  end
  else
     result.Clear;
if BuscaAuto  then
   Edit.Parent := EditParent;
sgDados.destroy;
Form.Destroy;

//finally
 //Screen.Cursor := VelhoCursor;
end;





end.
