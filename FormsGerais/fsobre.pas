unit fsobre;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  fSplash, StdCtrls, Buttons, ExtCtrls;

type
  TfrmSobre = class(TForm)
    Panel2: TPanel;
    BitBtn1: TBitBtn;
    procedure BitBtn1Click(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  frmSobre: TfrmSobre;

implementation

{$R *.DFM}

procedure TfrmSobre.BitBtn1Click(Sender: TObject);
begin
  inherited;
close;
end;

end.
