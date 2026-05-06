unit Funcoes_Obj;

interface

uses
  Windows, Messages, SysUtils, Classes, Controls,stdctrls,
   DBGrids,  comctrls, Db, Grids, DBCtrls; //, DBTables
type

  TCampo = class(TObject)
   campo         : string;
   cabecalho      : string;
   tamanho        : integer;
   Soma           : boolean;
   Total          : double;
   TotalGeral     : double;
  end;
  TStringCampos = class(TStringList)
  protected
    function GetCabecalho(index:Integer):string;
    procedure PutCabecalho(index:Integer;S : string);
    function GetTamanho(index:Integer):integer;
    procedure PutTamanho(index:Integer;I : integer);
    function GetSoma(index:Integer):boolean;
    procedure PutSoma(index:Integer;B : Boolean);
    function  GetTotal(index:Integer): double;
    procedure PutTotal(index:Integer;Vlr : Double);
    function  GetTotalGeral(index:Integer): double;
    procedure PutTotalGeral(index:Integer;Vlr : Double);
    function GetCampo(index:Integer):string;
    procedure PutCampo(index:Integer;S : string);

  public
    Procedure Add(const S: string);
    procedure AddValores(const S: string; cabecalho:string;
       tamanho:integer; soma: boolean; Total:double);

    property Campo[Index: Integer]: string read GetCampo write PutCampo;
    property Cabecalho[Index: Integer]: string read GetCabecalho write PutCabecalho;
    property Tamanho[Index: Integer]: integer read GetTamanho write PutTamanho;
    property Soma[Index: Integer]: boolean read GetSoma write PutSoma;
    property Total[Index: Integer]: double read GetTotal write PutTotal;
    property TotalGeral[Index: Integer]: double read GetTotalGeral write PutTotalGeral;

  end;

  TLinha  = class(TObject)
   cabecalho  : string;
   oEdite : TWinControl;
   Dado : TStrings;
  end;

  TStringLinhas = class(TStringList)
  protected
    function GetCabecalho(index:Integer):string;
    procedure PutCabecalho(index:Integer;S : string);
    function GetoEdite(index:Integer):TWinCOntrol;
    procedure PutoEdite(index:Integer;W : TWinCOntrol);
    function GetDado(index:Integer):TStrings;
    procedure PutDado(index:Integer;S : TStrings);

  public
    Procedure Add(const S: string);
   { procedure AddValores(const S: string; cabecalho:string;
       tamanho:integer; soma: boolean; Total:double);}

    property Cabecalho[Index: Integer]: string read GetCabecalho write PutCabecalho;
    property OEdite[Index: Integer]: TwinControl read GetoEdite write PutoEdite;
    property Dado[Index: Integer]: TStrings read GetDado write PutDado;

  end;









  TPesquisa = class(TPageControl)
  private
    procedure CamposEnter(Sender: TObject);
    procedure CamposSelectCell(Sender: TObject; ACol, ARow: Integer;
       var CanSelect: Boolean);
    procedure CamposGetEditMask(Sender: TObject; ACol,
            ARow: Integer; var Value: String);
    procedure comboBoxChange(Sender:TObject);
  public
  ///  LinhasPesq  : TStringList;
   // LinhasDados : TStringList;
    procedure NovaPagina(var OrdemCampo:TStringLinhas);
    procedure LimpaPagina;
  end;


  procedure ConfigureDBGrid(var DBGrid : TDBGRID; sbTotal :TStatusBar; Campos:TStringCampos);




implementation

procedure TStringCampos.Add(const S: string);
var
 ocampo : TCampo;
 i : integer;
begin
  i := inherited add(S);
  ocampo := TCampo.Create;
  ocampo.cabecalho := '';
  ocampo.campo := '';
  ocampo.tamanho   := 0;
  ocampo.soma := false;
  ocampo.total := 0.00;
  ocampo.totalgeral := 0.00;
  Objects[i] := ocampo;
end;

procedure TStringCampos.AddValores(const S: string; cabecalho:string;
       tamanho:integer; soma: boolean; Total:double);
var
 ocampo : TCampo;
begin
  ocampo := TCampo.Create;
  ocampo.cabecalho := cabecalho;
  ocampo.tamanho   := tamanho;
  ocampo.soma := soma;
  ocampo.campo := S;
  ocampo.total := total;
  ocampo.totalGeral := 0;
  inherited addObject(S,ocampo);
end;

function TStringCampos.GetCabecalho(index:Integer):string;
begin
 result := TCampo(Objects[Index]).cabecalho;
end;


function TStringCampos.GetCampo(index: Integer): string;
begin
  result := TCampo(Objects[Index]).campo;
end;

procedure TStringCampos.PutCabecalho(index:Integer;S : string);
begin
  TCampo(Objects[Index]).cabecalho := S;
end;

procedure TStringCampos.PutCampo(index: Integer; S: string);
begin
   TCampo(Objects[Index]).campo := S;
   Strings[index] := S;
end;

function TStringCampos.GetTamanho(index:Integer):integer;
begin
 result := TCampo(Objects[Index]).tamanho;
end;


procedure TStringCampos.PutTamanho(index:Integer;I : integer);
begin
  TCampo(Objects[Index]).tamanho := I;
end;

function TStringCampos.GetSoma(index:Integer):Boolean;
begin
 result := TCampo(Objects[Index]).Soma;
end;


procedure TStringCampos.PutSoma(index:Integer;B : Boolean);
begin
  TCampo(Objects[Index]).Soma := B;
end;

function TStringCampos.GetTotal(index:Integer):double;
begin
 result := TCampo(Objects[Index]).Total;
end;


procedure TStringCampos.PutTotal(index:Integer;Vlr : Double);
begin
  TCampo(Objects[Index]).Total := Vlr;
end;

function TStringCampos.GetTotalGeral(index:Integer):double;
begin
 result := TCampo(Objects[Index]).TotalGeral;
end;


procedure TStringCampos.PutTotalGeral(index:Integer;Vlr : Double);
begin
  TCampo(Objects[Index]).TotalGeral := Vlr;
end;

procedure ConfigureDBGrid(var DBGrid : TDBGRID; sbTotal :TStatusBar; Campos:TStringCampos);
var
i, ind : integer;

begin
for i:=0 to DBGrid.Columns.Count - 1 do
begin
   ind :=  Campos.IndexOf(DBGrid.Columns[i].FieldName);
   if ind = -1 then
      DBGrid.Columns[i].Visible := false
   else
   begin
     DBGrid.Columns[i].Title.Caption := Campos.Cabecalho[ind];       //TCampo(Campos.Objects[ind]).cabecalho;
     if TCampo(Campos.Objects[ind]).tamanho > 0 then
            DBGrid.Columns[i].Field.DisplayWidth := Campos.tamanho[ind] ;
     if DBGrid.Columns[i].Field.DataType in [ftfloat] then
     begin
        TFloatField(DBGrid.Columns[i].Field).EditFormat    := '#,###,##0.00';
        TFloatField(DBGrid.Columns[i].Field).DisplayFormat := '#,###,##0.00';
     end;
   end;
end;


sbTotal.Width := 14;
DBGrid.width := 14 + 14;
for i:=0 to DBGrid.Columns.Count - 1 do
begin
   if DBGrid.Columns[i].Visible then
   begin
      sbTotal.Panels.Add;
      sbTotal.Panels.Items[sbTotal.Panels.Count-1].Width := DBGrid.Columns[i].Width;
      sbTotal.Width := sbTotal.Width + DBGrid.Columns[i].Width;
      DBGrid.width := DBGrid.width + DBGrid.Columns[i].Width+2;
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
sbTotal.Top := DBGrid.Top + DBGrid.Height + 2;
sbTotal.Left := 14 + DBGrid.Left;

end;




///TStringLinhas
procedure TStringLinhas.Add(const S: string);
var
 olinha : TLinha;
 i : integer;
begin
  i := inherited add(S);
  olinha := TLinha.Create;
  olinha.cabecalho := '';
  olinha.OEdite   := nil;
  olinha.Dado := nil;
  Objects[i] := oLinha;
end;

function TStringLinhas.GetCabecalho(index:Integer):string;
begin
 result := TLinha(Objects[Index]).cabecalho;
end;


procedure TStringLinhas.PutCabecalho(index:Integer;S : string);
begin
  TLinha(Objects[Index]).cabecalho := S;
end;

function TStringLinhas.GetoEdite(index:Integer):TwinControl;
begin
 result := TLinha(Objects[Index]).oEdite;
end;


procedure TStringLinhas.PutoEdite(index:Integer; W : TWinControl);
begin
  TLinha(Objects[Index]).oEdite := W;
end;

function TStringLinhas.GetDado(index:Integer):TStrings;
begin
 result := TLinha(Objects[Index]).Dado;
end;


procedure TStringLinhas.PutDado(index:Integer; S : TStrings);
begin
  TLinha(Objects[Index]).Dado := S;
end;



//

procedure TPesquisa.NovaPagina(var OrdemCampo:TStringLinhas);
var
indcontrol,ind,i,ind2,alturalinha : integer;
oTab : TTabSheet;
classref : TClass;
begin

 oTab  := TTabSheet.Create(self.Parent);

 //with SELF AS TPageControl do
  // with TTabSheet.Create(self.Parent) do
 otab.PageControl := self;






 Pages[PageCount-1].Caption := 'Pesquisa '+inttostr(PageCount);
 with TStringGrid.Create(self) do
 begin
    Parent    := Pages[PageCount-1];
    FixedCols := 1;
    FixedRows := 1;
    options := options + [goDrawFocusSelected];
    //options := options - [goRangeSelect];
    options := options + [goEditing];
    Align := alClient;
   // onDrawCell := CamposDrawCell;
    onSelectCell  := CamposSelectCell;
    onEnter       := CamposEnter;
    onGetEditMask :=  CamposGetEditMask;
    Name := 'SG'+ inttostr(PageCount);
 end;
 indcontrol := -1;
 for ind := 0 to Pages[PageCount-1].ControlCount -1 do
    if Pages[PageCount-1].Controls[ind].ClassName = 'TStringGrid' then
       indcontrol := ind;
 if indcontrol = -1 then exit;

    //AtivoSg := nil;
 with TStringGrid(Pages[PageCount-1].Controls[indcontrol]) do
 begin
    RowCount := (OrdemCampo.Count+1);
    ColCount := 2;

    ColWidths[0] := (6*25);
    ColWidths[1] := (6*50);
                //cabecalho
    Cells[0,0]   := 'Campos';
    Cells[1,0]   := 'Descrição';

    alturalinha :=  DefaultRowHeight;
    for i := 0  to (OrdemCampo.Count - 1) do
    begin
        Cells[0,i+1] := OrdemCampo.cabecalho[i];

        if (OrdemCampo.oEdite[i] <> nil) and (TWinControl(OrdemCampo.oEdite[i]) is TCustomComboBox) then
        begin
           classref := TWinControl(OrdemCampo.oEdite[i]).classtype;
           if classref = TComboBox then
           with OrdemCampo.oEdite[i] as TComboBox  do
           begin
             Parent    :=  Pages[PageCount-1];
             onChange := comboBoxChange;
           end;
           if classref = TDBComboBox then
           with OrdemCampo.oEdite[i] as TDBComboBox  do
           begin
             Parent    :=  Pages[PageCount-1];
             onChange := comboBoxChange;
           end;
           Objects[1,i+1] :=  OrdemCampo.oEdite[i];
        end;
    end;

 end;

end;

procedure TPesquisa.LimpaPagina;
var
ind : integer;
PadSg : TStringGrid;

begin

 PadSg := nil;
 for ind := 0 to ActivePage.ControlCount -1 do
    if ActivePage.Controls[ind].ClassName = 'TStringGrid' then
        PadSg := TStringGrid(ActivePage.Controls[ind]);
 if PadSg <> nil then
    for ind := 0 to (PadSg.RowCount - 1) do
        PadSg.Cells[1,ind] := '';

end;







procedure TPesquisa.CamposSelectCell(Sender: TObject; ACol, ARow: Integer;
       var CanSelect: Boolean);
var
i : integer;
R : TRect;
classref : TClass;
begin
     with Sender as TStringGrid do
     begin
       if  (Objects[ACOL,AROW] <> nil) then
       begin
          R := CellRect(ACOL,AROW);
          R.Left   := (R.Left + Left);
          R.Right  := R.Right + Left;
          R.Top    := R.Top + Top;
          R.Bottom := R.Bottom + Top;
          if  (TWinControl(Objects[Acol,Arow]) is TCustomComboBox) then
          begin

              with Objects[Acol,Arow] as TCustomComboBox do
              begin
                if visible = false then
                begin
                if (R.Left <> Left) then
                   SetBounds(R.Left,R.Top,(R.Right+1)-R.Left,
                     (R.Bottom+1)-R.Top);
                  if items.Count > 0 then ItemIndex := Items.Indexof(Cells[aCol,aRow]);
                  visible := true;
                  BringtoFront;
                end;
              end;
          end;
       end;
       for i := 0 to RowCount-1 do
       begin
          if  (Objects[ACOL,i] <> nil) and (i <> AROW) then
              with Objects[ACOL,i] as TWinControl do  if visible = true then visible := false;

       end;
       refresh;
     end;
end;

procedure TPesquisa.CamposEnter(Sender: TObject);
var
R : TRect;
i : integer;
begin
  with Sender as TStringGrid do
  begin
    R := CellRect(Col,Row);
    R.Left   := (R.Left + Left);
    R.Right  := R.Right + Left;
    R.Top    := R.Top + Top;
    R.Bottom := R.Bottom + Top ;
    i := Row;
    if  (Objects[Col,Row] <> nil) and (TWinControl(Objects[Col,Row]) is TCustomComboBox) then
    begin
     if TWinControl(Objects[Col,Row]) is TComboBox then
     with Objects[Col,Row] as TComboBox do
     begin
       if (R.Left <> Left) then
         SetBounds(R.Left,R.Top,(R.Right+1)-R.Left,
               (R.Bottom+1)-R.Top);
         if visible = false then
         begin
            if items.Count > 0 then
               ItemIndex := Items.Indexof(Cells[Col,Row]);
            visible := true;
            BringtoFront;
         end;
     end;
     if TWinControl(Objects[Col,Row]) is TDBComboBox   then
     with Objects[Col,Row] as TDBComboBox do
     begin
       if (R.Left <> Left) then
         SetBounds(R.Left,R.Top,(R.Right+1)-R.Left,
               (R.Bottom+1)-R.Top);
         if visible = false then
         begin
            if items.Count > 0 then
               ItemIndex := Items.Indexof(Cells[Col,Row]);
            visible := true;
            BringtoFront;
         end;
     end;
    end;
   // end;
  end;
end;

procedure TPesquisa.CamposGetEditMask(Sender: TObject; ACol,
            ARow: Integer; var Value: String);
var
i,tam : integer;

begin
  with sender as TStringGrid do
  begin
    if Objects[ACol,Arow] = nil then
    begin
      tam := ColWidths[1];
      tam := tam div 6;
      value := '>';
      for i := 0 to tam do  value := value + 'C';
      value := value + ';0; ';
    end;
  end;

end;

procedure TPesquisa.comboBoxChange(Sender:TObject);
var
ind : integer;
PadSg : TStringGrid;
begin
 PadSg := nil;
 for ind := 0 to ActivePage.ControlCount -1 do
    if ActivePage.Controls[ind].ClassName = 'TStringGrid' then
        PadSg := TStringGrid(ActivePage.Controls[ind]);
 if PadSg <> nil then
    with Sender as TCustomComboBox do
       PadSg.Cells[PadSg.Col,PadSg.Row] := Text;

end;




end.
