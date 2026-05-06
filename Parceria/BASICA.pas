unit Basica;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Buttons, ExtCtrls;

type
  TfrmBasica = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    btnFecha: TBitBtn;
    procedure btnFechaClick(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  frmBasica: TfrmBasica;

implementation

{$R *.DFM}

procedure TfrmBasica.btnFechaClick(Sender: TObject);
begin
close;
end;

end.
