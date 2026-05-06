unit FQr4;

interface
{$ifndef QR}
uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
    ExtCtrls, QuickRpt, Qrctrls, funcoes;

type
  TFrmQr4 = class(TForm)
    QuickRep1: TQuickRep;
    QRSubDetalhe: TQRSubDetail;
    QRStringsREC: TQRStringsBand;
    QRExprLin1: TQRExpr;
    QRExprLin2: TQRExpr;
    QRLbEmpresa: TQRLabel;
    QRStringsBand1: TQRStringsBand;
    QRExpr1: TQRExpr;
    QRExpr2: TQRExpr;
    QRExpr3: TQRExpr;
    QRExpr4: TQRExpr;
    QRBand1: TQRBand;
    QRLbLocalData: TQRLabel;
    QRLBnOME: TQRLabel;
    QRShape1: TQRShape;
    QRExprLin3: TQRExpr;
    QRExprLin4: TQRExpr;
    QRExprLin5: TQRExpr;
    QRExprLin6: TQRExpr;
    QRExprLin7: TQRExpr;
    QRExprLin8: TQRExpr;
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FrmQr4: TFrmQr4;
{$endif}
implementation

{$R *.DFM}

end.
