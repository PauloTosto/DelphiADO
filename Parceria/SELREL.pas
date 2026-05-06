unit SelRel;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
   BASICA, StdCtrls, Buttons, ExtCtrls;

type
  TfrmSelRel = class(TfrmBasica)
    btnTela: TBitBtn;
    btnImp: TBitBtn;
    procedure FormClose(Sender: TObject; var Action: TCloseAction);

    private
      { Private declarations }
    protected
      { FRelato : TfrmRelato;
        FQuickRep : TquickRep; }
      procedure LimitaConsulta; virtual;
    public
      { Public declarations }
  end;

  // var
  // frmSelRel: TfrmSelRel;

implementation

{$R *.DFM}
{ TfrmSelRel }

procedure TfrmSelRel.LimitaConsulta;
begin

end;

procedure TfrmSelRel.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  inherited;
  Action := CAFREE;
end;

end.
