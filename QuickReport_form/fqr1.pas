unit fqr1;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  QuickRpt, ExtCtrls, Qrctrls;

type
  TFrmQr1 = class(TForm)
    QuickRep1: TQuickRep;
    QrBand1: TQRBand;
    QRPrincipal: TQRStringsBand;
    QRLabel1: TQRLabel;
    QRLbFazenda: TQRLabel;
    QRExpr1: TQRExpr;
    QRSysData1: TQRSysData;
    QRLabel2: TQRLabel;
    QRSubDetalhe: TQRSubDetail;
    QRDetalhe: TQRStringsBand;
    SummaryBand1: TQRBand;
    QRCabecalho: TQRGroup;
    ChildBand1: TQRChildBand;
    procedure QrBand1AfterPrint(Sender: TQRCustomBand;
      BandPrinted: Boolean);
    procedure ChildBand1AfterPrint(Sender: TQRCustomBand;
      BandPrinted: Boolean);

  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FrmQr1: TFrmQr1;

implementation

{$R *.DFM}


{procedure TFrmQr1.QrBand1AfterPrint(Sender: TQRCustomBand;
  BandPrinted: Boolean);
begin

end; }

procedure TFrmQr1.QrBand1AfterPrint(Sender: TQRCustomBand;
  BandPrinted: Boolean);
begin
if (bandPrinted = true) and (QuickRep1.pageNumber <> 1) then //( inttostr(QrExpr1.value.intResult) <> '1') then
begin
   if (QrDetalhe.Index > -1) and (QrDetalhe.Index < QrDetalhe.Items.Count - 1) then
   begin
      ChildBand1.Enabled := true;
   end;
end;

end;

procedure TFrmQr1.ChildBand1AfterPrint(Sender: TQRCustomBand;
  BandPrinted: Boolean);
begin
if BandPrinted = true then
   ChildBand1.Enabled := false;
end;

end.
