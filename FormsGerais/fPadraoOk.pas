unit fPadraoOk;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ExtCtrls;

type
  TFrmPadraoOk = class(TForm)
    Panel1: TPanel;
    Button1: TButton;
    Button2: TButton;
    procedure FormKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure Button1Click(Sender: TObject);
    procedure Button2Click(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FrmPadraoOk: TFrmPadraoOk;

implementation

{$R *.DFM}

procedure TFrmPadraoOk.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  if (key = vk_escape) then
  begin
     Button2.Click;
     exit;
  end
  else
  if (key = 13 ) then  Button1.Click
  else
    inherited;




end;

procedure TFrmPadraoOk.Button1Click(Sender: TObject);
begin
     ModalResult := mrOk;
end;

procedure TFrmPadraoOk.Button2Click(Sender: TObject);
begin
    ModalResult := mrCancel;
end;

end.
