unit funcoes_hist;

interface
uses
 Windows, Graphics, Forms, Buttons, ExtCtrls,Messages, SysUtils, Classes, Controls,stdctrls, Checklst,comctrls,mask,
  formdlg,   funcoes_edite, numedit, dbCtrls, db, funcoes_conversao,
  funcoes_class,funcoes_server,adodb;              //
           // funcoes_class,                                      //dmTRabalho,
                                                          //funcoes,
type

TObjDecode = class(Tobject)
  campolimpo : string;
  campodefault : string;
  modelo    : string;
  pos : array[0..3] of integer;
  pos2 : array[0..3] of integer;
  tam : array[0..3] of integer;
  dec : array[0..3] of integer;
  tipo : array[0..3] of char;
end;

  TCheckList_Edite = class(TCheckListBox)
  private
    antParent : TWinControl;
    Indice : integer;
    procedure AjusteAltura;
 //   procedure TransfValores(direcao:Integer);

  protected
    procedure KeyDown(var key: Word; Shift: TShiftState); override;
    procedure MouseDown(Button: TMouseButton; Shift: TShiftState;
        X, Y: Integer);override;
    function Peg_Dado: Boolean;
    procedure PonhaDefault;
    procedure CrieCheckList;
    function GetCampo(index1:Integer):string;
    procedure SetCampo(index1:Integer;campo:string);
  public
     Modificado  : Boolean;
     ControleEdite : TWinControl;
     constructor Create(AOwner: TComponent); override;
     destructor Destroy; override;
     procedure CheckListBox1Exit(Sender : TObject);

     property CampoLimpo[Index : Integer]:string read GetCampo write SetCampo;
     function EncontrePadrao: integer;

  published
  end;

  TDBEditCheckList = class(TDBEdit)
  private
    oList : TCheckList_Edite;
   protected
    procedure KeyDown(var key: Word; Shift: TShiftState); override;
   public
     constructor Create(AOwner: TComponent); override;
     destructor Destroy; override;

     procedure CrieCheckList;
   published
   end;




function TextoResposta(obj : TWinControl):string;
procedure PosicioneControle( obj : TWinControl; tcampo : string);
function posicioneCampo(tcampo,tsubcampo:string;pos,tam:integer):string;


function DecodeDados(tcampo,modelo:string):TObjDecode;







implementation

uses u_dmadofinan;

constructor TDBEditCheckList.Create(AOwner: TComponent);
begin
 inherited;
 oList :=   TCheckList_Edite.create(AOwner);
 oList.Parent := self;
 oList.antParent := self;
 oList.ControleEdite := self;
 oList.onExit := oList.CheckListBox1Exit;
end;

destructor TDBEditCheckList.Destroy;
begin
 olist.ControleEdite := nil;
 if olist <> nil then
 begin
   oList.Destroy;
 end;
 inherited;
end;

procedure TDBEditCheckList.KeyDown(var key: Word; Shift: TShiftState);
var
inicio_form : TRect;

  R: TRect;
  P: TPoint;
  Child: HWND;

begin
   if (ssAlt in Shift) and (key = vk_down) then
   begin
     oList.top    := top;
     oList.left   := left;  // + width

     inicio_form := self.Parent.ClientRect;
     if  ((left + width + oList.Width + 6) < inicio_Form.Right) and
         ((olist.Top + oList.Height) < inicio_form.Bottom)  then
     begin
         // preferencia do lado
        oList.left := left + width + 3;
     end
     else
     begin
        oList.top    := top + height;
        while ((olist.Top + oList.Height) > inicio_form.Bottom) and
          (olist.Top  > 0)  do
           oList.Top := oList.top - 1;

        while (olist.Top < (top+height)) and ((olist.Top + oList.Height) > Top) and (olist.top > 0) do
          oList.Top := oList.top - 1;
     end;

     oList.Parent := self.parent;

     oList.Visible := true;


     oList.indice := oList.EncontrePadrao;
     if oList.indice <> - 1 then
     begin
        oList.ItemIndex := oList.indice;
        oList.PonhaDefault;
     end;
     oList.SetFocus;
     key := 0;
   end;
   inherited KeyDown(Key, Shift);

end;

procedure TDBEditCheckList.crieCheckList;
begin
 oList.CrieCheckList;
end;




constructor TCheckList_Edite.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);


end;

destructor TCheckList_Edite.Destroy;
begin
  inherited Destroy;
end;


function Empty( buffer:string):Boolean;
begin
  result := false;
  if trim(buffer) = '' then
     result := true
  else if buffer = '  /  /  ' then
     result := true;
end;



procedure TCheckList_Edite.KeyDown(var key: Word; Shift: TShiftState);
begin
   if (key = 13) then
   begin
      if (ItemIndex > -1) then
         if (Peg_Dado = true) and (ControleEdite <> nil) then
         begin
            ControleEdite.SetFocus;
            self.visible := false;
            if TDBEDit(ControleEdite).text <> self.Items[ItemIndex] then
            begin
               if (ControleEdite as TDBEdit).Field.DataSet.state in [dsBrowse] then
                  (ControleEdite as TDBEdit).Field.DataSet.Edit;
               TDBEDit(ControleEdite).text := self.Items[ItemIndex];
            end;   
            if ItemIndex <> -1 then
            begin
               Items[ItemIndex] := TObjDecode(Items.Objects[ItemIndex]).campolimpo;
            end;
             if Indice <> -1 then
            begin
               TObjDecode(Items.Objects[Indice]).campodefault := TObjDecode(Items.Objects[Indice]).campolimpo;
               Items[Indice] := TObjDecode(Items.Objects[Indice]).campolimpo;
               Indice := -1;
            end;
         end;
      key := 0
   end;
   if (key = vk_escape) then
   begin
      if ControleEdite <> nil then
      begin
         ControleEdite.SetFocus;
         self.visible := false;
         if Indice <> -1 then
         begin
            TObjDecode(Items.Objects[Indice]).campodefault := TObjDecode(Items.Objects[Indice]).campolimpo;
            Items[Indice] := TObjDecode(Items.Objects[Indice]).campolimpo;
            indice := -1;
         end;
         if ItemIndex <> -1 then
         begin
            Items[ItemIndex] := TObjDecode(Items.Objects[ItemIndex]).campolimpo;
         end;

      end;
   end;
   inherited KeyDown(Key, Shift);
end;

procedure TCheckList_Edite.MouseDown(Button: TMouseButton; Shift: TShiftState;
      X, Y: Integer);
begin
  inherited;
  if ItemIndex <> -1 then
  begin
     if checked[ItemIndex] then
        Peg_Dado
     else
        PonhaDefault;

  end;
end;




procedure TCheckList_Edite.PonhaDefault;
var
 j : Integer;
 selecao : Boolean;
begin
selecao := false;

begin
  self.Items.Strings[self.ItemIndex] := TObjDecode(self.Items.Objects[self.ItemIndex]).CampoDefault;
end;
 SELF.Checked[ItemIndex] := Selecao;


end;



Function TCheckList_Edite.Peg_Dado : Boolean;

var
  i,j, ttaborder,z : Integer;
  Form: TFormDlgForm;
  Ponto: TPoint;
  col: Integer;

  Inicio : TPoint;
  altura,tamanho : Integer;
  Inicio_Linha , inicio_form: TRect;
  inicio_check, left_check : integer;

  esquerda,cima : integer;
  objinfo : TObjDecode;

  pos_letra : integer;
  pos_esquerda : integer;
begin

  result := False;

  Inicio_linha := ItemRect(ItemIndex);
  inicio_check := top + inicio_linha.top;
  left_check   := left + inicio_linha.left + (6 * 3) + 1 ; // + (inicio_linha.Right - inicio_linha.Left) + 6;

  altura := inicio_linha.Bottom-inicio_linha.Top + 1;

  tamanho := width - ((6 * 3) + 1);

  inicio := self.Parent.ClientOrigin; // o parent é tabshet
  inicio_form := self.Parent.ClientRect;
  // y é top e x é left

  cima :=   inicio.y + inicio_check ; //inicio_check; // + inicio_check + Inicio_linha.Top;
  esquerda := inicio.x + left_check ; //left_check; //  + inicio_linha.left +

  if (esquerda + tamanho) > (inicio_form.Right + inicio.x) then
     tamanho := ((inicio_form.Right + inicio.x) - esquerda);

    //  (; // + inicio_linha.Right + left_check;

   objinfo := TObjDecode(self.Items.Objects[itemindex]);
   for j := 0 to 2 do
   begin
      if objinfo.tam[j] <> 0 then
        result := true;
   end;
   if result = false then exit;



   Form := TFormDlgForm.Create(Application);
   with Form do
   try
   begin

      Align := alnone;
      Canvas.Font := self.Canvas.font;
      //Ponto := GetAveCharSizeMaiuscula(Canvas);
      caption := '';
      borderIcons := [];
      borderstyle := bsNone; //BsSingle;
      Borderwidth := 1;

//      BorderStyle := bsnone;

      // Tamanho da área cliente do Form

      POnto := GetAveMaiuscula(Canvas);
      ClientWidth := tamanho;
      ClientHeight :=  self.ItemHeight; //+MulDiv(1, DialogUnits.Y, 8); //MulDiv(63, DialogUnits.Y, 8);

      font := self.font;
      color := self.color;

      Left := esquerda ; //esquerda+left_check; // inicio.Y;
      Top  := cima + 1 ; //cima+inicio_check; //inicio.X + inicio_linha.top + inicio_check;

      ttaborder := 0;
      altura := 0;
      pos_letra := 1;
      tamanho := 0;

      for j := 0 to 2 do
      begin
         if objinfo.tam[j] = 0 then break;
         if (pos_letra < (objinfo.pos2[j])) then
         begin
            with TLabel.Create(form) do
            begin
              parent := form;
              caption  := copy(objinfo.campolimpo,pos_letra,(objinfo.pos2[j]-pos_letra));
              height := form.Height-1;
              font := self.font;
              top    := 1;
              width   :=  length(caption) * ponto.x;
              left   := tamanho; //pos_esquerda;// (pos_letra * 6);
              enabled := True;
              visible := true;
              tabstop := false;
              tamanho := tamanho + width;
            end;
         end;
         if objinfo.tipo[j] = 'C' then
            with TEdit.Create(form) do
            begin
              charcase := ecUpperCase;
              parent := form;
              text   := copy(self.Items.Strings[self.ItemIndex],objinfo.pos2[j],objinfo.tam[j]);
              height := form.Height-1;
              //autosize := false;
              font := self.font;
              width  := length(text) * ponto.x;
              maxlength := objinfo.tam[j];
              top    := 1;//inicio_linha.top;
              left   := tamanho;
              enabled := True;
              visible := true;
              tamanho := tamanho + width;
              tabstop := true;
            end
            else
            if objinfo.tipo[j] = 'N' then
            with TEditNum.Create(form) do
            begin
              charcase := ecUpperCase;
              parent := form;
              text   := copy(self.Items.Strings[self.ItemIndex],objinfo.pos2[j],objinfo.tam[j]);
              height := form.Height-1;


              //autosize := false;
              font := self.font;
              width  := length(text) * ponto.x;
              maxlength := objinfo.tam[j];
              maxInteiros := objinfo.tam[j]-objinfo.dec[j];
              Decimal     := objinfo.dec[j];
              top    := 1;//inicio_linha.top;
              left   := tamanho;
              enabled := True;
              visible := true;
              tamanho := tamanho + width;
              tabstop := true;
            end;


          pos_letra := objinfo.pos2[j] +  objinfo.tam[j];
      end;
      if pos_letra < length(objinfo.campolimpo) then
      begin
        with TLabel.Create(form) do
        begin
            parent := form;
            caption  := copy(objinfo.campolimpo,pos_letra,((length(objinfo.campolimpo)+ 1)-pos_letra));
            height := form.Height-1;
            font := self.font;
            top    := 1;
            width   :=  length(caption) * ponto.x;
            left   := tamanho; //pos_esquerda;// (pos_letra * 6);
            tamanho := tamanho + width;
            enabled := True;
            visible := true;
         end;
      end;
   end;




   if ShowModal = mrOk then
      Result := True
   else
      result := false;

   finally
       if (Result = true)  then
       begin
          modificado := true;
          j := 0;
          self.Items.Strings[self.ItemIndex] := objinfo.campolimpo;
          for i := 0 to (Form.ControlCount - 1) do
          begin
             if  TWinControl(Form.Controls[i]) is TCustomEdit then
             begin

                if  TWinControl(Form.Controls[i]) is TEdit then
                   self.Items.Strings[self.ItemIndex] := posicioneCampo(self.Items.Strings[self.ItemIndex],
                      TEdit(Form.Controls[i]).Text,objinfo.pos2[j],objinfo.tam[j])
                else
                    self.Items.Strings[self.ItemIndex] := posicioneCampo(self.Items.Strings[self.ItemIndex],
                      Complete(TEditNum(Form.Controls[i]).Text,objinfo.tam[j]) ,objinfo.pos2[j],objinfo.tam[j]);
                INC(j,1);
             end;

          end;
       end;
       Form.Free;
    end;

end;



function TextoResposta(obj : TWinControl):string;
  begin
  result := '';
    if obj.classtype = TCustomEdit then
    begin
        with obj as TCustomEdit do
        result  := text;
        exit;
    end;
    if obj.classtype = TMaskEdit then
    begin
        with obj as TMaskEdit do
        result  := text;
        exit;
    end;
    if obj is TCustomComBoBox then
    begin
        with obj as TCustomComBoBox do
        begin
           if itemindex > -1 then
              result  := Items[ItemIndex]
           else
              result := '';
        end;
        exit;
    end;
    if obj is TCustomListBox then
    begin
        with obj as TCustomListBox do
        begin
           if itemindex > -1 then
              result  := Items[ItemIndex]
           else
              result := '';
        end;
        exit;
    end;

 end;





Function TCheckList_Edite.GetCampo(index1:Integer):string;
begin
   result := TObjDecode(self.Items.Objects[index1]).campoLimpo;
end;

Procedure TCheckList_Edite.SetCampo(index1:Integer;campo:string);
begin
   TObjDecode(self.Items.Objects[index1]).campoLimpo := campo;
end;




procedure TCheckList_Edite.CrieCheckList;
var
 i,j : integer;
 tamlinha : integer;
   DialogUnits: TPoint;
 tobj : TObjDecode;
 adoDataset : TAdoDataSet;
 begin
  modificado := false;

  Clear;
  adoDataset := TAdoDataSet.Create(nil);
  Left := 0;
  Top  := 18;
  Width:= 120;
  Style := lbOwnerDrawFixed;
  ItemHeight := 16;
  IntegralHeight := true;
  TabOrder := 0;
  tamlinha := 0;
  sorted := true;
  adoDataset := DevolveQuery('SELECT * FROM HISTOR',dmadofinan.PATH_ESCRITOR,'',adoDataset);

  with adoDataSet do
  begin
    first;
    while not eof do
    begin
     tobj := TObjDecode(DecodeDados(FieldbyName('DESCRI').asString,FieldbyName('MODELO').asString));
     if length(tobj.campolimpo) > tamlinha then
         tamlinha := length(tobj.campolimpo);
     Items.AddObject(tobj.campolimpo,tobj);
     next;
    end;
    active := false;
  end;
 // i := Teste.Add('');  // veficar se os objetos criados precisam dar o free, mesmo depois da cestruicao do Parent



  DialogUnits := GetAveMaiuscula(Canvas);
  Width := (tamLinha + 4) * DialogUnits.X;
  AjusteAltura;
  //TransfValores(0); //1- pega do geral para  o tabsheet,


end;

procedure TCheckList_edite.AjusteAltura;
var
i,j : Integer;
begin
    if Items.Count > 0 then
    begin
       Height := 4 * ItemHeight; //((Items.Count+1) * ItemHeight);
       {for i := 0 to Items.Count-1 do
         for j := 0 to 2 do
             if not Empty(Teste.Dado[i,j]) then
                  Checked[i] := true;}
    end;
end;

procedure TCheckList_edite.CheckListBox1Exit(Sender: TObject);
begin
  if AntParent <> nil then
     parent := antParent;
  inherited;

end;

function TCheckList_Edite.EncontrePadrao:integer;
var
i, j ,tindice, ind, primo_j: integer;
tcampo, tsubcampo: string;
Indices : TStringList;
objDecode : TObjDecode;
begin
 Indices := TStringList.Create;
 result := -1;
 if not sorted then exit;
 tcampo := (ControleEdite as TDBEdit).Text;
 tsubcampo := '';
 primo_j := 0; // como está ordenado cada novo caracter acrescentado que gera uma nova pesquisa
               // quando está ordenado
 for i := 0 to strlen(PChar(tcampo)) do
 begin
    tsubcampo := tsubcampo + string(PChar(tcampo)[i]);
    tindice := -1;
    j := primo_j;
    while j < Items.Count  do
    begin
       if copy(TObjDecode(Items.Objects[j]).campolimpo,1,(i+1)) = tsubcampo then
       begin
          if tindice = -1 then
          begin
             primo_j := j;
             Indices.Clear;
             tindice := j;
          end;
          Indices.Add(inttostr(j));
       end;
       INC(j,1);
    end;
    if indices.Count = 1 then break;
    if tindice = - 1 then break;
 end;
 if indices.Count = 0 then exit;
 tsubcampo := '';
 j := 0;
 for i := 0 to Indices.Count - 1 do
 begin
    objDecode := TObjDecode(Items.Objects[strtoint(Indices[i])]);
    ind := 0;
    while ind <  strlen(PChar(tcampo)) do
    begin
       if (high(objDecode.pos2) > j) and (ind = (objDecode.pos2[j] - 1)) then
       begin
         for tindice := 0 to objDecode.tam[j] -1  do
         begin
             tsubcampo := tsubcampo + ' ';
             INC(IND,1);
         end;
         INC(J,1);
       end
       else
       begin
           tsubcampo := tsubcampo + string(PChar(tcampo)[ind]);
           INC(IND,1);
       end;

    end;
    tsubcampo := tsubcampo + #0;
    if tsubcampo = objDecode.campolimpo then
    begin
       result := strtoint(Indices[i]);
       TObjDecode(Items.Objects[strtoint(Indices[i])]).campoDefault := tcampo;
       break;
    end;
    tsubcampo := '';
    j := 0;
 end;

 Indices.Free;
end;



function DecodeDados(tcampo,modelo:string):TObjDecode;
var
i, ind ,  tam,dec, num_objs : integer;
tsubcampo : string;
tipo : string;
quantosCampos : integer;
begin

result := TObjDecode.Create;

result.campodefault := '';
result.modelo    := modelo;
quantoscampos := 0;
for i := 0 to strlen(PChar(tcampo)) do
    if PChar(tcampo)[i] = '*' then
        INC(quantoscampos,1);


result.campolimpo := '';
num_objs := 0;
for i := 0 to strlen(PChar(tcampo)) do
    if PChar(tcampo)[i] <> '*' then
       result.campolimpo := result.campolimpo + string(PChar(tcampo)[i])
    else
    begin
        tsubcampo := '';
        tipo := '';
        tam := 0;
        dec := 0;
        ind := POs('*',modelo);
        if ind > 0 then
        begin
           Delete(modelo,1,ind);
           ind := Pos(')',modelo);
           if ind > 0 then
           begin
              tsubcampo := copy(modelo,1,ind);
              Delete(modelo,1,ind);
             ind := Pos('(',tsubcampo);
             if ind > 0 then
             begin
                Delete(tsubcampo,1,ind);
                tipo := copy(tsubcampo,1,1);
                Delete(tsubcampo,1,2);
                ind := Pos(',',tsubcampo);
                if ind > 0 then
                begin
                   try
                     tam := strtoint(copy(tsubcampo,1,(ind-1)));
                     Delete(tsubcampo,1,ind);
                     ind := Pos(')',tsubcampo);
                     if ind > 0 then
                        dec := strtoint(copy(tsubcampo,1,(ind-1)));
                   except
                     tipo := '';
                     tam := 0;
                     dec := 0;
                   end;
                end;
             end;
          end;
        end;
        if tam > 0 then
        begin
          result.tam[num_objs] := tam;
          result.pos[num_objs] := i;
          result.pos2[num_objs] := (i+1);
          if num_objs <> 0 then
          begin
            result.pos2[num_objs] := result.pos2[num_objs] - 1;
            for ind := 0 to (Num_objs - 1) do
                result.pos2[num_objs] := result.pos2[num_objs] +
                 (result.tam[ind]) ;
          end;
          result.dec[num_objs] := dec;
          result.tipo[num_objs] := PChar(tipo)[0];
          INC(num_objs,1);
          if num_objs < quantoscampos then
             for ind := 0 to (tam-1) do
               result.campolimpo := result.campolimpo + ' '
          else
             for ind := 0 to (tam-1) do
               result.campolimpo := result.campolimpo + ' ';
        end;
    end;

result.campodefault := result.campolimpo;
end;

function posicioneCampo(tcampo,tsubcampo:string;pos,tam:integer):string;

var
i , tinc: integer;
begin
result := '';
tinc := 0;
for i := 0 to length(tcampo) do
   if (( (pos -1)+ tinc) = i) and (tinc < length(tsubcampo)) then
   begin
      result := result + string(PChar(tsubcampo)[tinc]);
      INC(tinc,1);
   end
   else
      result := result + string(PChar(tcampo)[i]);



end;

procedure PosicioneControle(obj : TWinControl; tcampo : string);
  begin
   if obj.classtype = TCustomEdit then
   begin
      with obj as TCustomEdit do
        text := tcampo;
        exit;
    end;
    if obj.classtype = TMaskEdit then
   begin
      with obj as TMaskEdit do
        text := tcampo;
        exit;
    end;

    if obj is TCustomComBoBox then
    begin
        with obj as TCustomComBoBox do
        begin
           itemindex := Items.Indexof(tcampo);

        end;
        exit;
    end;
    if obj is TCustomListBox then
    begin
        with obj as TCustomListBox do
        begin
           itemindex := Items.Indexof(tcampo);
        end;
        exit;
    end;

 end;














end.
