unit fqrImpCheq;

interface
{$ifndef QR}
uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
   ExtCtrls, Qrctrls,printers,QRPrntr, QuickRpt;

type
  TfrmQRImpCheq = class(TForm)
    QuickRep1: TQuickRep;
    QRStringsCheque: TQRStringsBand;
    QRExprValor: TQRExpr;
    QRExprExt1: TQRExpr;
    QRExprExt2: TQRExpr;
    QRExprtTit: TQRExpr;
    QRExprLocalDia: TQRExpr;
    QRLbLocal: TQRLabel;
    QRExprLocalMes: TQRExpr;
    QRExprLocalAno: TQRExpr;
    QRBand1: TQRBand;
    procedure QRStringsChequeAfterPrint(Sender: TQRCustomBand;
      BandPrinted: Boolean);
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
  frmQRImpCheq: TfrmQRImpCheq;

implementation

{$R *.DFM}

procedure TfrmQRImpCheq.QRStringsChequeAfterPrint(Sender: TQRCustomBand;
  BandPrinted: Boolean);
begin
if BandPrinted = true then
   with Sender as TQRStringsBand do
      TControleImp(Items.Objects[index]).Imprimiu := '1';
end;
{$else}
implementation
{$endif}

end.
