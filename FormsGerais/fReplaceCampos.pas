unit fReplaceCampos;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, Vcl.Mask, Vcl.Grids,
  Vcl.DBGrids, Vcl.ExtCtrls;

type
  TFrmReplaceCampos = class(TForm)
    Panel1: TPanel;
    btnCancel: TButton;
    btnOk: TButton;
    mePARA: TMaskEdit;
    meDE: TMaskEdit;
    Label1: TLabel;
    Label2: TLabel;
    Label3: TLabel;
    lbCampo: TLabel;
    procedure FormActivate(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormShow(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
    oDbGrid : TDBGrid;
  end;

var
  FrmReplaceCampos: TFrmReplaceCampos;

implementation

{$R *.dfm}

procedure TFrmReplaceCampos.FormActivate(Sender: TObject);
//var
 //oPoint, oPoint2 : TPoint;
begin
{    if odbGrid = nil then self.Close;
    oPoint2 := odbGrid.ClientOrigin;

    self.Top :=oPoint2.Y - self.Height ;
    self.Left :=oPoint2.X ;
 }

end;

procedure TFrmReplaceCampos.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  //
      Action := caFree;

end;

procedure TFrmReplaceCampos.FormCreate(Sender: TObject);
begin
 //
end;

procedure TFrmReplaceCampos.FormShow(Sender: TObject);
//
var
 oPoint, oPoint2 : TPoint;

begin
    if odbGrid = nil then self.Close;
    oPoint2 := odbGrid.ClientOrigin;

    self.Top :=oPoint2.Y - self.Height ;
    self.Left :=oPoint2.X ;
    lbCampo.Caption := odbGrid.Columns[odbGrid.SelectedIndex].Title.Caption;
    meDe.EditMask := odbGrid.SelectedField.EditMask;
    mePARA.EditMask := odbGrid.SelectedField.EditMask;




end;

end.
