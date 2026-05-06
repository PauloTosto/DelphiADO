unit fQrDBIMP;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  QuickRpt, Qrctrls, ExtCtrls;

type
  TfrmQrDBImp = class(TForm)
    QuickRep1: TQuickRep;
    QrBand2: TQRBand;
    QRLbEmpresa: TQRLabel;
    QRLabel2: TQRLabel;
    QRSysData1: TQRSysData;
    QRExpPagina: TQRExpr;
    QRLbRelatorio: TQRLabel;
    QrColuna: TQRChildBand;
    QRDBStrings: TQRBand;
    QRBandTot: TQRBand;
    QRLabel1: TQRLabel;
    QRTotal: TQRLabel;
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  frmQrDBImp: TfrmQrDBImp;


implementation

{$R *.DFM}

end.
