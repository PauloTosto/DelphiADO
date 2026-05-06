unit fqrInforme;

interface
{$ifndef QR}
uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
   ExtCtrls, Qrctrls,printers,QRPrntr, QuickRpt;

type
  TfrmQRInforme = class(TForm)
    QuickRep1: TQuickRep;
    QRStringsBand1: TQRStringsBand;
    QRExprExt1: TQRExpr;
  private
    { Private declarations }
  public
    { Public declarations }
  end;

TControleImp = class(TObject)
  imprimiu : char;
  ncontrole : integer;
end;

var
  frmQRInforme: TfrmQRInforme;
{$endif}
implementation

{$R *.DFM}





end.
