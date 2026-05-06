unit fImpCheque;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ExtCtrls, Grids, ComCtrls,     Mask,
    Db, nTableAdo, StdCtrls, Buttons,Printers,
  Menus,AdoDB,funcoes_server,AdoInt,funcoes_conversao;//,funcoes;
                                     //QRPrntr,QuickRpt,
type
  TFrmImpCheque = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    sgCheque: TStringGrid;
    tlbLitSaldo: TLabel;
    tlbSdo: TLabel;
    BitBtn1: TBitBtn;
    MainMenu1: TMainMenu;
    Ferramentas1: TMenuItem;
    ImprimeCheque1: TMenuItem;
    ImprimeRecibo1: TMenuItem;
    GraveNCheques1: TMenuItem;
    LibereNCheque1: TMenuItem;
    EditaCPF1: TMenuItem;
    Sair1: TMenuItem;
    BitBtn2: TBitBtn;

    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure BitBtn1Click(Sender: TObject);
    procedure sgChequeDrawCell(Sender: TObject; ACol, ARow: Integer;
      Rect: TRect; State: TGridDrawState);
    procedure Grave1Click(Sender: TObject);
    procedure LibereNCheque1Click(Sender: TObject);
    procedure ImprimeRecibo1Click(Sender: TObject);
    procedure Sair1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
  private
    { Private declarations }
  public
    oFiltro : TAdoFiltroEspecial;
    ListaReg : TStrings;
    adoCheque :TAdoDataSet;
    { Public declarations }
  end;

TRegistroFin = class(TObject)
  data    : string;
  forn    : string;
  valor   : double;
  hist    : string;
  doc     : string;
  doc_fisc     : string;
  ctafinan : string;
  ListBMark   : TList;
  impcheque : char;
end;

 TObjetoVariant = class(TObject)
   bookmark : TBytes;//OleVariant;
 end;


var
  FrmImpCheque: TFrmImpCheque;

implementation

uses u_dmadofinan, fqrImpCheq, fEscolhaBco, fimpRecibo;//,dmFinanc;

{$R *.DFM}

procedure TFrmImpCheque.FormCreate(Sender: TObject);
var
objReg : TRegistroFin;
i,j : integer;
ind1,linhas,colunas : integer;
ponto :Tpoint;
tot : double;
obvariant : TObjetoVariant;
begin

Application.CreateForm(TFrmEscolhaBco,FrmEscolhaBco);
Application.CreateForm(TFrmImpRecibo,FrmImpRecibo);
oFiltro := TAdoFiltroEspecial.Create(self);
ListaReg := TStringList.Create;
AdoCheque := TAdoDAtaSet.Create(self);
AdoCheque.Recordset  := dmadoFinan.oPagar.oTable.Recordset.Clone(adLockReadOnly);
  ListaReg.Clear;
  tot := 0;
  with oFiltro  do
  begin
     oTable := AdoCheque; //.Name := 'tblCheque';
     otable.First;
     with oTable do
     begin
      while not eof do
      begin
        if FieldbyName('FORN').asString = '' then
        begin
          Next;
          continue;
        end;
        tot := tot + fieldbyName('VALOR').AsFloat;
        ind1 := ListaReg.IndexOf(fieldbyName('FORN').AsString + fieldbyName('DATA').asString + fieldbyName('CREDITO').AsString);
        if ind1 = -1 then
        begin
           objReg := TRegistroFin.Create;
           objReg.forn := fieldbyName('FORN').AsString;
           objReg.data := fieldbyName('DATA').AsString;
           objReg.valor := fieldbyName('VALOR').AsFloat;
           objReg.doc   := fieldbyName('DOC').asString;
           objReg.doc_fisc   := fieldbyName('DOC_FISC').asString;
           objReg.hist  := fieldbyName('HIST').asString;
           objReg.ctaFinan  := fieldbyName('CREDITO').asString;

           objReg.ListBMark := TList.Create;
           obvariant := TObjetoVariant.Create;
           obvariant.bookmark := GetBookmark;
           ObjReg.ListBMark.Add(obvariant);
           ListaReg.AddObject(fieldbyName('FORN').AsString + fieldbyName('DATA').asString+ fieldbyName('CREDITO').AsString,objReg);
        end
        else
        begin
           objreg := TRegistroFin(ListaReg.Objects[ind1]);
           objReg.valor := objReg.Valor + fieldbyName('VALOR').AsFloat;
           objReg.doc   := fieldbyName('DOC').asString;
           if not fieldbyName('DOC_FISC').isnull then
              objReg.doc_fisc   :=  objreg.doc_fisc + '/'+ fieldbyName('DOC_FISC').asString;
           objReg.hist  := objReg.Hist + fieldbyName('HIST').asString;
           obvariant := TObjetoVariant.Create;
          // obvariant.bookmark := Recordset.Bookmark;
           obvariant.bookmark := GetBookmark;
           ObjReg.ListBMark.Add(obvariant);
           ListaReg.Objects[ind1] := objReg;
        end;
        Next;
      end;
     end;
     with SgCheque do
     begin
       ponto := GetAveCharSize(Canvas);
       for ind1 := 0 to RowCount - 1 do
           Rows[ind1].Clear;
       for ind1 := 0 to ColCount - 1 do
          Cols[ind1].Clear;

       ColCount := 4+2+2;  // data ,produto, entrega, fecha, saldo
       FixedRows := 1;
       FixedCols := 1;
  // ponto.x := 6;
       RowCount := ListaReg.Count +1;
      // tam da coluna fixa
       ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
       Colunas := 1;
       linhas  := 0;
       Cells[colunas,linhas] :=  'Data';
       ColWidths[colunas] := 14 * ponto.x;
       INC(Colunas,1);

       Cells[colunas,linhas] := 'Valor_R$    ';
       ColWidths[colunas] := 14* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
       Cells[colunas,linhas] := completestring(Canvas,Cells[colunas,0],ColWidths[colunas],false);
       INC(Colunas,1);

       Cells[colunas,linhas] := 'Titular';
       ColWidths[colunas] := 40* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
       INC(Colunas,1);

       Cells[colunas,linhas] := 'N.Cheque';
       ColWidths[colunas] := 14* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
       INC(Colunas,1);

       Cells[colunas,linhas] := 'Historico';
       ColWidths[colunas] := 40* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
       INC(Colunas,1);

       Cells[colunas,linhas] := 'CPF';
       ColWidths[colunas] := 14* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
       INC(Colunas,1);


       Cells[colunas,linhas] := 'RG';
       ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
       INC(Colunas,1);



       linhas  := FixedRows;
       colunas := FixedCols;

       for ind1 := 0 to ListaReg.Count - 1 do
       begin
         if (RowCount-1) < linhas then
             RowCount := Linhas + 1 ;
         objReg := TRegistroFin(ListaReg.Objects[ind1]);
         objreg.impcheque := '0';
         Objects[1,linhas] := objReg;
         Cells[1,linhas] :=  objReg.Data;
         Cells[2,linhas] :=  CompleteString(Canvas,floattostrf(objReg.Valor,ffnumber,12,2),ColWidths[2],false);
         Cells[3,linhas] :=  objReg.Forn;
         Cells[4,linhas] :=  objReg.Doc;
         Cells[5,linhas] :=  objReg.Hist;

         INC(linhas,1);
       end;
     end;
  end;
  tlbSdo.caption := floattoStrF((tot),ffnumber,12,2);

end;

procedure TFrmImpCheque.FormDestroy(Sender: TObject);
begin

if dmadoFinan.oPagar.DbGrid <> nil then
   dmadoFinan.oPagar.DbGrid.refresh;
adocheque.Destroy;
frmEscolhaBco.Destroy;
frmImpRecibo.Destroy;
ListaReg.Destroy;
end;


procedure TFrmImpCheque.BitBtn1Click(Sender: TObject);
var
mselecao : TGridRect;
i : integer;
begin
    frmEscolhaBco.sgCheque := sgCheque;
    frmEscolhaBco.ShowModal;
    frmEscolhaBco.Refresh;

mselecao := sgCheque.Selection;  // linhas selecionadas

for i := 1 to sgCheque.RowCount - 1 do
begin
    if (mSelecao.Top > i) then
        continue;
    if (mSelecao.Bottom < i) then
        break;
  //  if TRegistroFin(sgCheque.Objects[1,i]).impCheque = '1' then
       SgCheque.Cells[4,i] :=  TRegistroFin(SgCheque.Objects[1,i]).doc;

end;



end;

procedure TFrmImpCheque.sgChequeDrawCell(Sender: TObject; ACol,
  ARow: Integer; Rect: TRect; State: TGridDrawState);
var
cor_ant : TColor;
begin
 if ACol <> 4 then exit;
 with sender as TStringGrid do
 begin
    if (Arow<>0) and (TRegistroFin(Objects[1,Arow]).impCheque = '1') and (Cells[ACol,ARow] <> '')  then
    begin
       cor_ant := Canvas.Font.Color;
       Canvas.Font.Color := clRed;
       Canvas.FillRect(Rect);
       Canvas.TextOut(Rect.Left,Rect.Top,Cells[ACol,ARow]);
       Canvas.Font.Color := cor_ant;
    end;
 end;

end;

procedure TFrmImpCheque.Grave1Click(Sender: TObject);
var
i, j : integer;
mselecao : TGridRect;
bMark : TBookMark;
tipofiltro : boolean;
begin

dmadoFinan.DesligueConfirma := true;
mSelecao := FrmImpCheque.sgCheque.Selection;  // linhas selecionadas
//with oFiltro.oTable do
//begin
bMark := dmadoFinan.oPagar.oTable.GetBookmark;
for i := 1 to sgCheque.RowCount - 1 do
begin
    if (mSelecao.Top > i) then
        continue;
    if (mSelecao.Bottom < i) then
        break;
    if TRegistroFin(sgCheque.Objects[1,i]).impCheque = '1' then
    begin // grave
        for j := 0 to TRegistroFin(sgCheque.Objects[1,i]).ListBMark.Count - 1 do
        begin
           if TRegistroFin(sgCheque.Objects[1,i]).ListBMark[j] <> nil then
           begin
              dmadoFinan.oPagar.oTable.GotoBookmark(TobjetoVariant(TRegistroFin(sgCheque.Objects[1,i]).ListBMark[j]).bookmark);
              dmadoFinan.oPagar.oTable.Edit;
              dmadoFinan.oPagar.oTable.FieldByName('DOC').asString :=
                   TRegistroFin(sgCheque.Objects[1,i]).doc;
//              GraveRegistro(dmadoFinan.oPagar.oTable,dmadofinan.PATH_ESCRITOR,'MOV_FIN');
              dmadoFinan.oPagar.oTable.Post;

           end;
           TRegistroFin(sgCheque.Objects[1,i]).ImpCheque := '0';
        end;
    end;
end;
if bMark <> nil then
begin
   dmadoFinan.oPagar.oTable.GotoBookmark(bMark);
end;
sgCheque.Refresh;
dmadoFinan.DesligueConfirma := false;
end;

procedure TFrmImpCheque.LibereNCheque1Click(Sender: TObject);
var
i, j : integer;
mselecao : TGridRect;
begin
mselecao := FrmImpCheque.sgCheque.Selection;  // linhas selecionadas
for i := 1 to sgCheque.RowCount - 1 do
begin
    if (mSelecao.Top > i) then
        continue;
    if (mSelecao.Bottom < i) then
        break;
    if TRegistroFin(sgCheque.Objects[1,i]).impCheque = '1' then
       TRegistroFin(sgCheque.Objects[1,i]).ImpCheque := '0';
end;

sgCheque.Refresh;
end;

procedure TFrmImpCheque.ImprimeRecibo1Click(Sender: TObject);
begin

  frmImpRecibo.SgRecibo      := sgCheque;
  frmImpRecibo.TipoRecibo := 1;
  frmImpRecibo.ShowModal;
end;


procedure TFrmImpCheque.Sair1Click(Sender: TObject);
begin
Close;
end;

procedure TFrmImpCheque.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
    action := caFree;
end;

end.
