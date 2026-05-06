unit F_ListBoxF2;
interface
uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Mask, DBCtrls, ListForm;

 type

 TListBoxDialog = class(TComponent)
  private
  FLines : TStrings;
  FSelected : Integer;
  FTitle : string;

  function GetSelItem: string;

//  protected
  //  procedure KeyDown(var key: Word; Shift: TShiftState); override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    function Execute: Boolean;
    property SelItem: string read GetSelItem;
    procedure SetLines(Value : TStrings);
    function GetLines : TStrings;

  published
  property Lines:TStrings read getLines write SetLines;
  property Selected: Integer read FSelected write FSelected;
  property Title : string read
   FTitle write FTitle;
  end;


implementation


constructor TListBoxDialog.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FLines := TStringList.Create;
  FTitle := '';
end;

destructor TListBoxDialog.Destroy;
begin
  FLines.Free;
  inherited Destroy;
end;

function TListBoxDialog.GetSelItem: string;
begin
  if selected >= 0 then
     Result := FLines[Selected]
  else
     Result := '';
end;
function TListBoxDialog.GetLines : TStrings;
begin
  Result := FLines;
end;

procedure TListBoxDialog.SetLines(value:TStrings);
begin
  FLines.Assign(Value);
end;

function TListBoxDialog.Execute: Boolean;
var
 ListBoxForm : TListBoxForm;
begin
 if Flines.Count = 0 then
    raise EStringListError.Create('Nenhum Item na Lista');
 ListBoxForm := TlistBoxForm.Create(self);
 try
    ListBoxForm.ListBox1.Items := FLines;
    ListBoxForm.ListBox1.ItemIndex := FSelected;
    ListBoxForm.Caption := FTitle;
    if ListBoxForm.ShowModal = mrOk then
       begin
       Result := True;
       Selected := ListBoxForm.ListBox1.ItemIndex;
       end
    else
       Result := False;

 finally
    ListBoxForm.Destroy;
 end;
end;


end.
