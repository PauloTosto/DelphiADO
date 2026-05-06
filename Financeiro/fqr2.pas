unit fqr2;

interface
{$ifndef QR}
uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ExtCtrls, QuickRpt, Qrctrls, funcoes;

type
  TFrmQr2 = class(TForm)
    QuickRep1: TQuickRep;
    QRSubDetalhe: TQRSubDetail;
    QRStringsREC: TQRStringsBand;
    QRLabel1: TQRLabel;
    QRExprLin1: TQRExpr;
    QRExprLin2: TQRExpr;
    QRStringsBand1: TQRStringsBand;
    QRExpr1: TQRExpr;
    QRExpr2: TQRExpr;
    QRBand1: TQRBand;
    QRLbLocalData: TQRLabel;
    QRLBnOME: TQRLabel;
    QRShape1: TQRShape;
    QRExpr3: TQRExpr;
    QRExpr4: TQRExpr;
    QRLbEmpresa: TQRLabel;
    QRDoc: TQRLabel;
  private
    { Private declarations }
  public
    { Public declarations }
  end;


var
  FrmQr2: TFrmQr2;
 {$endif}
implementation

{$R *.DFM}

end.
