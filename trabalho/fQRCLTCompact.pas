unit fQRCLTCompact;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  QuickRpt, Qrctrls, ExtCtrls, StdCtrls;

type
  TFrmQRCLTCompact = class(TForm)
    QuickRep1: TQuickRep;
    QrBand2: TQRBand;
    QRLbEmpresa: TQRLabel;
    QRExpr1: TQRExpr;
    QRLbRelatorio: TQRLabel;
    QrColuna: TQRChildBand;
    QRStrings: TQRStringsBand;
    QRLabel2: TQRLabel;
    QRFazenda: TQRLabel;
    QRExprPg: TQRExpr;
    QRLabel1: TQRLabel;
    PageFooterBand1: TQRBand;
    QRLabel3: TQRLabel;
    QRTotal: TQRBand;
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FrmQRCLTCompact: TFrmQRCLTCompact;

implementation

{$R *.DFM}

procedure TFrmQRCLTCompact.FormClose(Sender: TObject; var Action: TCloseAction);
begin
action := CAFREE;
end;

end.
