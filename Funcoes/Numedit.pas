unit NumEdit;

interface

uses
  SysUtils, WinTypes, WinProcs, Messages, Classes, Graphics, Controls,
  Forms, Dialogs, StdCtrls, menus;

type
  TCustomNum = class(TCustomEdit)
  private
    { Private declarations }
    lDecimal   : integer;
    lInteiros  : integer;  { Numero maximo de digitos da parte inteira }
    lNumVal    : Extended;
    lAlign     : Boolean;
    lFormat    : TFloatFormat;
    procedure fn_setInteiros(lValue : Integer);
    procedure fn_SetDecimal(lValue : Integer);
    procedure fn_SetFormat(lValue : TFloatFormat);
    procedure fn_SetNumVal(lValue : Extended);
    procedure fn_SetAlign(lValue : Boolean);
    function  fn_ConvNum  : boolean;
    function  fn_LimpaNum : string;
    procedure fn_Alinha;

  protected
    { Protected declarations }
    procedure KeyPress(var Key: Char); override;
    function  fn_ValidaKey(var lKey : Char): Boolean;
    procedure DoEnter; override;
    procedure DoExit; override;
    procedure Change; override;
    property  Decimal  : integer      read lDecimal   write fn_SetDecimal;
    property  Format   : TFloatFormat read lFormat    write fn_SetFormat;
    property  NumVal   : Extended     read lNumval    write fn_SetNumVal;
    property  Align    : Boolean      read lAlign     write fn_SetAlign;
    { Propriedade que indica se ira controlar o numero de inteiros de acordo com maxlength e decimal }
    property MaxInteiros: Integer     read lInteiros  write fn_setInteiros  default 0;
  public
    { Public declarations }
    constructor Create(AOwner: TComponent);

  published
    { Published declarations }
  end;

  TEditNum = class(TCustomNum)
  public
    constructor Create(AOwner: TComponent);
    destructor Destroy;
    { Public declarations }
  published
    property MaxInteiros;
    property AutoSelect;
    property AutoSize;
    property BorderStyle;
    property CharCase;
    property Color;
    property Ctl3D;
    property Decimal;
    property DragCursor;
    property DragMode;
    property Enabled;
    property Font;
    property Format;
    property HideSelection;
    property MaxLength;
    property NumVal;
    property OEMConvert;
    property ParentColor;
    property ParentCtl3D;
    property ParentFont;
    property ParentShowHint;
    property PasswordChar;
    property PopupMenu;
    property ReadOnly;
    property ShowHint;
    property TabOrder;
    property TabStop;
    property Visible;
    property OnChange;
    property OnClick;
    property OnDblClick;
    property OnDragDrop;
    property OnDragOver;
    property OnEndDrag;
    property OnEnter;
    property OnExit;
    property OnKeyDown;
    property OnKeyPress;
    property OnKeyUp;
    property OnMouseDown;
    property OnMouseMove;
    property OnMouseUp;
    {$IFDEF WINDOWS}
    {$ELSE}
    property OnStartDrag;
    {$ENDIF}
  end;


procedure Register;

implementation

constructor TEditNum.Create(AOwner: TComponent);
begin
     inherited create(AOwner);
end;
destructor TEditNum.Destroy;
begin
     inherited;
end;


constructor TCustomNum.Create(AOwner: TComponent);
begin
     inherited create(AOwner);

     Text := '0'+SysUtils.FormatSettings.DecimalSeparator+'00';
     Decimal := 2;
     Format  := ffFixed;
     NumVal  := 0;
     Align   := TRUE;

end;

procedure TCustomNum.fn_setInteiros(lValue : Integer);
begin
  lInteiros := lValue;
end;

procedure TCustomNum.KeyPress(var Key: Char);
var lTexto : string;
    i, lTotInteiro, lselstart, lsinal : integer;
begin
     inherited KeyPress(Key);

     if fn_ValidaKey(Key) then
     begin
{        fn_FormatText(Key);
          Key := #0;
          fn_SendKey(VK_END);
          change;}
     end;

     // Este Bloco foi inserido por Geisa em 24/08/2000 p/
     // efetuar o controle do numero maximo de digitos inteiros no numedit

     { Se controla numero maximo de digitos inteiros }
     if (lInteiros > 0) and (key >= '0') and (Key <= '9') then
     begin
        lsinal := 0;

        { Se nao tem casas decimais }
        if (lDecimal = 0) then
        begin
           lTotInteiro := length(trim(Text));
           { Se o numero tem sinal desconsidera-o na contagm do tamanho }
           if  copy(trim(Text),1,1) = '-' then
             lTotInteiro := lTotInteiro - 1;
           if (lTotInteiro >= lInteiros) and (sellength <=0) then
              Key := #0;
        end
        else
        begin
           { posicao do ponto decimal }
           i := pos(SysUtils.FormatSettings.DecimalSeparator, Text);
           if i = 0 then
              lTotInteiro := length(trim(Text))
           else
              lTotInteiro := i-1;

           if  copy(trim(Text),1,1) = '-' then
               lsinal := 1;

           lTotInteiro := lTotInteiro - lsinal;

           { Se nao tiver ponto decimal e o numero de digitos for maior que o numero maximo de Inteiros}
           if (lTotInteiro >= lInteiros) and (i = 0) and (sellength <=0) then {(SelStart >= lInteiros) and}
           begin
              {  insere o ponto decimal }
              if (key <> SysUtils.FormatSettings.DecimalSeparator) then
              begin
                lTexto    := copy(Text,1,lInteiros+lsinal) + SysUtils.FormatSettings.DecimalSeparator + copy(Text,lInteiros+lsinal+1,length(Text));
                lselstart := SelStart;
                Text      := lTexto;
                SelStart  := lSelstart + 1;
              end;
           end
           { Se a parte inteira esta com o tamanho maximo permitido }
           { e o usuario esta tentando incluir outro digito }
           else if (lTotInteiro >= lInteiros) and (SelStart < i) then
           begin
               if (SelLength = 0) then
                  Key := #0
               { Se o cursor (bloco selecionado) esta posicinado na virgula }
               else if SelStart = i-1 then
                  Key := #0;
           end;
        end;
     end;

end;


function TCustomNum.fn_ValidaKey(var lKey : char) : Boolean;
var i : integer;
begin

     Result := False;

     if (Word(lKey) = VK_BACK ) then {or (Word(lKey) = VK_DELETE) then}
          Result   := True
     else if (lKey =',') or (lKey = '.') then
     begin
         i := Pos(SysUtils.FormatSettings.DecimalSeparator, Text);
         if (i = 0) or (self.SelLength=length(text)) then
         begin
            lKey := SysUtils.FormatSettings.DecimalSeparator;
            Result := True;
         end;
     end
     else if (Ord(lKey) >= 42) and (Ord(lKey) <= 57) then
         Result := True;


{   if Result then
        if Length(FloatToStrF(lNumText,ffFixed,15,lDecimal)) + 1 > lNums then
           Result := False;
}

     if Not Result then lKey := #0;


end;

procedure TCustomNum.fn_Setdecimal(lValue : Integer) ;
begin
     If lValue = lDecimal then
        exit;

     lDecimal := lValue;

     fn_ConvNum;
end;

procedure TCustomNum.fn_SetFormat(lValue : TFloatFormat);
begin
     if lValue = lFormat then
        exit;

     lFormat := lValue;
     fn_ConvNum;

end;

procedure TCustomNum.fn_SetNumVal(lValue : Extended);
begin
     if lValue = lNumVal then
        exit;

     lNumVal := lValue;

     try
        Text := FloatToStrF(lNumVal,ffFixed,18,18);
     except
       begin
         lNumVal := 0;
         Text   := '0';
       end
     end;

     fn_ConvNum;

end;

procedure TCustomNum.fn_SetAlign(lValue : Boolean);
begin
     if lValue = lAlign then
        exit;

     lAlign := lValue;
end;

procedure TCustomNum.DoEnter;
begin
{$IFDEF WINDOWS}
{$ELSE}
   Text := Trim(Text);
{$ENDIF}
   Text := fn_LimpaNum;
   inherited DoEnter;
   Self.SelectAll;

end;

procedure TCustomNum.DoExit;
begin
   if fn_ConvNum then
      inherited DoExit
   else
       Self.Setfocus;
end;

function TCustomNum.fn_ConvNum : boolean;
var lText : string;
    lVal  : Extended;
begin


     lText := fn_LimpaNum;
     if ltext = '' then
        ltext := '0';

     if Trim(ltext) = '-' then
       ltext := '0';

     try
        lVal := StrToFloat(lText);
     except on  E:EConvertError do
       begin
            Result := False;
            exit;
       end
     end;

     lText := FloatToStrF(lVal,lFormat,15, lDecimal);

     if (lText = 'NAN') or (lText = 'INF') or (lText = '-INF') then
     Begin
          Result := False;
          exit;
     end;

     lNumVal := lVal;
     Text    := lText;
     If lalign Then
       fn_alinha;
     Result  := True;

end;

function  TCustomNum.fn_LimpaNum : string;
var lAux   : String;
    lText  : string;
    lFlDec : boolean;
    i      : integer;
begin
     lAux   := Text;
     lText  := '';
     lFlDec := False;

     For i := 1 To Length(lAux) do
        if (lAux[i] = SysUtils.FormatSettings.DecimalSeparator)  and (not lFldec) then
           lText := lText+ lAux[i]
        else if (lAux[i] = '-')  then
        begin
// 21/07/98 - Erro Detectado por Bebel e Martinha
//         if i = 1 then
                lText := lText+ lAux[i]
        end
        else if (lAux[i] <> SysUtils.FormatSettings.DecimalSeparator) and (lAux[i] <> SysUtils.FormatSettings.ThousandSeparator) and
                (lAux[i] <> '+') and (lAux[i] <> '*') and (lAux[i] <> '/') and
                (Ord(lAux[i]) >= 42) and (Ord(lAux[i]) <= 57) then
            lText := lText+ lAux[i];

     Result := lText;
end;

procedure TCustomNum.fn_Alinha;
var lTamSpace, lTam,i : integer;
    lCanvas : TCanvas;
    ltext   : string;
    lComp    : TComponent;
begin
     lText        := Self.Text;
     lCanvas      := TCanvas.Create;
     lcomp        := Owner;
     { 29/07/98 - Alterado por Angelo, Martinha e Rogerio devido a erro quando
                  o owner era tabsheet }
     while not(lComp is TForm) do
           lComp := lComp.Owner;

     lCanvas      := TForm(lComp).Canvas;

     lCanvas.Font := Self.Font;

     lTamSpace := lCanvas.TextWidth(' ');
     lTam      := lCanvas.TextWidth(lText);

     if lTam > Self.Width then
        exit;

     lTam := (Self.width - lTam) div lTamSpace;

     if (Self.BorderStyle = bsSingle) and (not Self.Ctl3d) then
        lTam := lTam-1
     else if (Self.BorderStyle = bsSingle) and (Self.Ctl3d) then
        lTam := lTam-2;

     For i := 1 to lTam do
         ltext := ' ' + lText;

     Text := lText;

end;

procedure TCustomNum.Change;
var lText : string;
begin

     lText := fn_LimpaNum;
     if ltext = '' then
        ltext := '0';

     try
        lNumVal := StrToFloat(lText);
     except on  E:EConvertError do
       begin
            exit;
       end
     end;
     
     inherited Change;
end;


procedure Register;
begin
  RegisterComponents('Papo', [TEditNum]);
end;

end.
