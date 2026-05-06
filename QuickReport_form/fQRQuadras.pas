unit fQRQuadras;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  QuickRpt, ExtCtrls, Qrctrls;

type
  TfrmQRQuadras = class(TForm)
    QuickRep1: TQuickRep;
    QRStrings: TQRStringsBand;
    QRBand1: TQRBand;
    QRBand2: TQRBand;
    QRExpr1: TQRExpr;
    QRLabel1: TQRLabel;
    QRLabel2: TQRLabel;
    QRShape1: TQRShape;
    QRShape3: TQRShape;
    QRShape4: TQRShape;
    QRShape2: TQRShape;
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  frmQRQuadras: TfrmQRQuadras;

implementation

{$R *.DFM}

end.
