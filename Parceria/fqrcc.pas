unit fqrcc;

interface
{$ifndef QR}
uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Qrctrls, QuickRpt, ExtCtrls;

type
  TFRMQRCC = class(TForm)
    QuickRep1: TQuickRep;
    QRCabecalho: TQRBand;
    QRLabel5: TQRLabel;
    QRLabPeriodo: TQRLabel;
    QRLabel4: TQRLabel;
    QRLabel6: TQRLabel;
    QRDBOutorgado: TQRDBText;
    QRLabel1: TQRLabel;
    QRDBGleba: TQRDBText;
    QRBand2: TQRBand;
    QRLabel7: TQRLabel;
    QRSubDetail1: TQRSubDetail;
    QRStrings: TQRStringsBand;
    QRShape1: TQRShape;
    QRExpr1: TQRExpr;
    QRExpr3: TQRExpr;
    QRExpr4: TQRExpr;
    QRExpr5: TQRExpr;
    QRExpr6: TQRExpr;
    QRShape2: TQRShape;
    QRShape4: TQRShape;
    QRShapeString2: TQRShape;
    QRShapeString3: TQRShape;
    QRShapeString4: TQRShape;
    QRShapeString5: TQRShape;
    QRRodapeDin: TQRBand;
    QRShapeRodape: TQRShape;
    procedure QRSubDetail1NeedData(Sender: TObject; var MoreData: Boolean);
    procedure QuickRep1NeedData(Sender: TObject; var MoreData: Boolean);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FRMQRCC: TFRMQRCC;

implementation

uses FCCParceiro;

{$R *.DFM}

procedure TFRMQRCC.QRSubDetail1NeedData(Sender: TObject;
  var MoreData: Boolean);

var
i,j : integer;
tlinha : string;
tcampo : string;
begin
  if MoredaTa = true then
  begin
    frmCCparceiro.ApronteResultado(-1);
    QRStrings.Items.Clear;
    for i := 0 to frmCCParceiro.sgResult.RowCount - 1 do
    begin
       tlinha := '';

       for j := 1 to frmCCParceiro.sgResult.ColCount - 1 do
       begin
          tcampo := '';
          if i = 0 then
             tcampo := frmCCParceiro.sgResult.Cells[j,i]
          else
          begin
             if (j = 1) and (frmCCParceiro.sgResult.Cells[j,i] = '') then
                 break;
             tcampo := frmCCParceiro.sgResult.Cells[j,i];
          end;
          tcampo := trim(tcampo);
          if j < 3 then
             while (length(tcampo) < (frmCCParceiro.sgResult.ColWidths[j] div 6)) do
                 tcampo := tcampo + ' '
          else
             while (length(tcampo) < (frmCCParceiro.sgResult.ColWidths[j] div 6)) do
                 tcampo := ' '+tcampo;

          tlinha := tlinha + tcampo;
       end;
       if tlinha <> '' then
          QRStrings.Items.add(tlinha);
    end;

  end;

end;

procedure TFRMQRCC.QuickRep1NeedData(Sender: TObject;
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
{$else}
implementation
{$endif}
end.
