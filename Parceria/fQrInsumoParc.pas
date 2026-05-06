unit fQrInsumoParc;

interface

{$ifndef QR}
uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Qrctrls, QuickRpt, ExtCtrls, DB;

type
  TfrmQRInsumoParc = class(TForm)
    QuickRep1: TQuickRep;
    QRCabecalho: TQRBand;
    QRLabel5: TQRLabel;
    QRLabel4: TQRLabel;
    QRLabel6: TQRLabel;
    QRDBOutorgado: TQRDBText;
    QRLabel1: TQRLabel;
    QRDBGleba: TQRDBText;
    QRLabel8: TQRLabel;
    QRLabel9: TQRLabel;
    QRSubDetail1: TQRSubDetail;
    QRSDinheiro: TQRStringsBand;
    QRExpr2: TQRExpr;
    QRExpr7: TQRExpr;
    QRExpr8: TQRExpr;
    QRExpr9: TQRExpr;
    QRShapeDin2: TQRShape;
    QRShape9: TQRShape;
    QRShape11: TQRShape;
    QRShape12: TQRShape;
    QRShape13: TQRShape;
    QRRodapeDin: TQRBand;
    QRShapeRodape: TQRShape;
    QRLabLocalData: TQRLabel;
    QRLabel3: TQRLabel;
    QRShapeDin1: TQRShape;
    QRSubDetail2: TQRSubDetail;
    QRLabel10: TQRLabel;
    QRLabel11: TQRLabel;
    QRLabel12: TQRLabel;
    QRLabel13: TQRLabel;
    QRLabel14: TQRLabel;
    QRDBFazenda: TQRDBText;
    QRLabel7: TQRLabel;
    QRInicio: TQRLabel;
    QRFim: TQRLabel;
    QRDBAssinatura: TQRDBText;
    QRShape1: TQRShape;
    procedure QuickRep1NeedData(Sender: TObject; var MoreData: Boolean);
    procedure QRSubDetail1NeedData(Sender: TObject; var MoreData: Boolean);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  frmQRInsumoParc: TfrmQRInsumoParc;

implementation

uses FInsParc;

{$R *.DFM}

procedure TfrmQRInsumoParc.QuickRep1NeedData(Sender: TObject;
  var MoreData: Boolean);
begin
  if MoreData = true then
  begin
    with Sender as TQuickRep do
    begin
       DataSet.Next;
    end;
  end;

end;

procedure TfrmQRInsumoParc.QRSubDetail1NeedData(Sender: TObject;
  var MoreData: Boolean);

var
i,j : integer;
tlinha : string;
tcampo : string;
begin
  if MoredaTa = true then
  begin
    FrmInsParc.ApronteDinheiro(-1);
    //if FrmInsParc.sgDinheiro.RowCount = 0 then
     //  exit;
    QRSDinheiro.Items.Clear;
    for i := 0 to FrmInsParc.sgDinheiro.RowCount - 1 do
    begin
       tlinha := '';
       for j := 1 to FrmInsParc.sgDinheiro.ColCount - 1 do
       begin
        tcampo := '';
          if i = 0 then
             tcampo := FrmInsParc.sgDinheiro.Cells[j,i]
          else
          begin
             //if (j = 1) and (FrmInsParc.sgDinheiro.Cells[j,i] = '') then
              //   break;
             tcampo := FrmInsParc.sgDinheiro.Cells[j,i];
          end;
          tcampo := trim(tcampo);
          if (j = 2) or (j = 3) then
          begin
             while (length(tcampo) < (FrmInsParc.sgDinheiro.ColWidths[j] div 6)) do
                 tcampo := tcampo + ' ';
             if length(tcampo) > (FrmInsParc.sgDinheiro.ColWidths[j] div 6) then
                tcampo := copy(tcampo,1,(FrmInsParc.sgDinheiro.ColWidths[j] div 6));
          end
          else
             while (length(tcampo) < (FrmInsParc.sgDinheiro.ColWidths[j] div 6)) do
                 tcampo := ' '+tcampo;

          tlinha := tlinha + tcampo;
       end;
       if tlinha <> '' then
          QRSDinheiro.Items.add(tlinha);
    end;
  end;

end;

procedure TfrmQRInsumoParc.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
action := CAFREE;
end;

{$else}
implementation
{$endif}
end.
