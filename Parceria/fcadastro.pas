unit fcadastro;

interface

uses
  Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, DBCtrls, DB, Buttons, Mask, ExtCtrls,//Parc2_Cto,
 ComCtrls, DBEdit1;  //DBTables,    nTable1,

type
  TfrmCadParceiro = class(TForm)
    ScrollBox: TScrollBox;
    Label1: TLabel;
    Label2: TLabel;
    Panel2: TPanel;
    DBEdit11: TDBEdit1;
    DBEdit12: TDBEdit1;
    DBEdit14: TDBEdit1;
    Label3: TLabel;
    Label4: TLabel;
    DBEdit15: TDBEdit1;
    Label5: TLabel;
    Label6: TLabel;
    DBEdit17: TDBEdit1;
    DBEdit18: TDBEdit1;
    Label7: TLabel;
    Label8: TLabel;
    DBComboBox1: TDBComboBox;
    Label9: TLabel;
    DBEdit1: TDBEdit;
    DBEdit2: TDBEdit;
    procedure FormKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure TesteData(Sender: TField);
    procedure FormActivate(Sender: TObject);
    procedure FormDeactivate(Sender: TObject);
  private
    { private declarations }

  public
    { public declarations }
    textant : string;
  end;

var
  frmCadParceiro: TfrmCadParceiro;

implementation

uses DM, DmTrabalho, SelPar;

{$R *.DFM}





procedure TFrmCadParceiro.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin

  if (key = vk_escape) then
  begin
      if (ActiveControl.ClassName = 'TDBEdit1') then
      begin
         if not (TDBEdit1(ActiveControl).DataSource.DataSet.State in [dsEdit,dsInsert]) then
            close;
      end
      else
         close;
  end;
end;



procedure TfrmCadParceiro.TesteData(Sender: TField);
begin
//  inherited;
     if  Text <> '  /  /  ' then
     begin
     try
        strToDate(Text);
     except
        on EConvertError do
        begin
           ShowMessage('Data Invalida');
           SetFocus;
        end
     end;
     end;
end;
procedure TfrmCadParceiro.FormActivate(Sender: TObject);
var
i : integer;
tnameFocus : string;
inicio : integer;
begin
  inicio := -1;
  with Frm2Parc_Cto.DBGrid1 do begin
     tnameFocus := Columns[SelectedIndex].FieldName;
  end;
  for i := 0 to ComponentCount - 1 do
  begin
      if Components[i].ClassName = 'TDBEdit1' then
         with Components[i] as TDBEdit1 do
         begin
             if Field <> nil then
                if Field.FieldName = tnameFocus then inicio := i;

          end;
  end;
  if inicio <> -1 then
  begin
     self.ActiveControl := TWinControl(Components[inicio]);
  end;
end;



procedure TfrmCadParceiro.FormDeactivate(Sender: TObject);
begin
 try
  if (frmSelPar.DsParc.Dataset.State in [dsEdit,dsInsert]) and
      (FrmSelPar.DsParc.Dataset.modified = true)
       then
       FrmSelPar.DsParc.Dataset.post
  else
  begin
      Keybd_Event(VK_ESCAPE,0,0,0);
      Keybd_Event(VK_ESCAPE,0,KEYEVENTF_KEYUP,0);
  end;

  Keybd_Event(VK_ESCAPE,0,0,0);
  Keybd_Event(VK_ESCAPE,0,KEYEVENTF_KEYUP,0);
 except
   begin
   Keybd_Event(VK_ESCAPE,0,0,0);
   Keybd_Event(VK_ESCAPE,0,KEYEVENTF_KEYUP,0);
   Keybd_Event(VK_ESCAPE,0,0,0);
   Keybd_Event(VK_ESCAPE,0,KEYEVENTF_KEYUP,0);
   end
  end;


end;

end.
