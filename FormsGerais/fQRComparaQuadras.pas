unit fQRComparaQuadras;

interface
{$ifndef QR}
uses Windows, SysUtils, Messages, Classes, Graphics, Controls,
  StdCtrls, ExtCtrls, Forms, Quickrpt, QRCtrls;

type
  TfrmQRComparaQuadras = class(TQuickRep)
    QRBand1: TQRBand;
    QRBand2: TQRBand;
    QRStrings: TQRStringsBand;
    QRExpr1: TQRExpr;
  private

  public

  end;

var
  frmQRComparaQuadras: TfrmQRComparaQuadras;
{$endif}
implementation

{$R *.DFM}

end.
