unit fQrCCParc;

interface
{$ifndef QR}
uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Qrctrls, QuickRpt, ExtCtrls, DB,  funcoes, StdCtrls;

type
  TFrmQrCCParc = class(TForm)
    QuickRep1: TQuickRep;
    QRCabecalho: TQRBand;
    QRLabel5: TQRLabel;
    QRLabPeriodo: TQRLabel;
    QRBand2: TQRBand;
    QRLabel4: TQRLabel;
    QRLabel6: TQRLabel;
    QRDBOutorgado: TQRDBText;
    QRLabel1: TQRLabel;
    QRDBGleba: TQRDBText;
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
    QRSDinheiro: TQRStringsBand;
    QRExpr2: TQRExpr;
    QRExpr7: TQRExpr;
    QRExpr8: TQRExpr;
    QRExpr9: TQRExpr;
    QRExpr10: TQRExpr;
    QRShapeDin1: TQRShape;
    QRShapeDin2: TQRShape;
    QRShape9: TQRShape;
    QRShape10: TQRShape;
    QRShape11: TQRShape;
    QRShape12: TQRShape;
    QRShape13: TQRShape;
    QRSubDetail2: TQRSubDetail;
    QRLabel3: TQRLabel;
    QRShape3: TQRShape;
    QRLabel7: TQRLabel;
    QRRodapeDin: TQRBand;
    QRShapeRodape: TQRShape;
    QRDBContrato: TQRDBText;
    QRLabel2: TQRLabel;
    QRDBInicio: TQRDBText;
    QRLabel8: TQRLabel;
    QRDBFim: TQRDBText;
    QRLabel9: TQRLabel;
    QRSubDetail3: TQRSubDetail;
    QRSResult: TQRStringsBand;
    QRExpr11: TQRExpr;
    QRExpr12: TQRExpr;
    QRExpr13: TQRExpr;
    QRShape5: TQRShape;
    QRExpr14: TQRExpr;
    QRExpr15: TQRExpr;
    QRShape6: TQRShape;
    QRShape7: TQRShape;
    QRShape8: TQRShape;
    QRShape16: TQRShape;
    QRShape17: TQRShape;
    QRShape18: TQRShape;
    QRLabel10: TQRLabel;
    QRShape15: TQRShape;

    procedure QRSubDetail1NeedData(Sender: TObject; var MoreData: Boolean);
    procedure QuickRep1NeedData(Sender: TObject; var MoreData: Boolean);
    procedure QRStringsBeforePrint(Sender: TQRCustomBand;
      var PrintBand: Boolean);
    procedure QRSDinheiroBeforePrint(Sender: TQRCustomBand;
      var PrintBand: Boolean);
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
  private
    { Private declarations }
  public
    ExcluiResultado : Boolean;
    { Public declarations }
  end;

var
  FrmQrCCParc: TFrmQrCCParc;

implementation
uses fccParceiro;
{$R *.DFM}

procedure TFrmQrCCParc.QRSubDetail1NeedData(Sender: TObject;
  var MoreData: Boolean);
var
i,j : integer;
tlinha : string;
tcampo : string;
begin
  if MoredaTa = true then
  begin
    frmCCparceiro.ApronteProduto(-1);
    QRStrings.Items.Clear;
    for i := 0 to frmCCParceiro.sgProd.RowCount - 1 do
    begin
       tlinha := '';

       for j := 1 to frmCCParceiro.sgProd.ColCount - 1 do
       begin
          tcampo := '';
          if i = 0 then
             tcampo := frmCCParceiro.sgProd.Cells[j,i]
          else
          begin
             if (j = 1) and (frmCCParceiro.sgProd.Cells[j,i] = '') then
                 break;
             tcampo := frmCCParceiro.sgProd.Cells[j,i];
          end;
          tcampo := trim(tcampo);
          if j < 3 then
             while (length(tcampo) < (frmCCParceiro.sgProd.ColWidths[j] div 6)) do
                 tcampo := tcampo + ' '
          else
             while (length(tcampo) < (frmCCParceiro.sgProd.ColWidths[j] div 6)) do
                 tcampo := ' '+tcampo;

          tlinha := tlinha + tcampo;
       end;
       if tlinha <> '' then
          QRStrings.Items.add(tlinha);
    end;


    frmCCparceiro.ApronteDinheiro(-1);
    QRSDinheiro.Items.Clear;
    for i := 0 to frmCCParceiro.sgDinheiro.RowCount - 1 do
    begin
       tlinha := '';
       for j := 1 to frmCCParceiro.sgDinheiro.ColCount - 1 do
       begin
        tcampo := '';
          if i = 0 then
             tcampo := frmCCParceiro.sgDinheiro.Cells[j,i]
          else
          begin
             if (j = 1) and (frmCCParceiro.sgDinheiro.Cells[j,i] = '') then
                 break;
             tcampo := frmCCParceiro.sgDinheiro.Cells[j,i];
          end;
          tcampo := trim(tcampo);
          if j < 3 then
             while (length(tcampo) < (frmCCParceiro.sgDinheiro.ColWidths[j] div 6)) do
                 tcampo := tcampo + ' '
          else
             while (length(tcampo) < (frmCCParceiro.sgDinheiro.ColWidths[j] div 6)) do
                 tcampo := ' '+tcampo;

          tlinha := tlinha + tcampo;
       end;
       if tlinha <> '' then
          QRSDinheiro.Items.add(tlinha);
    end;

    if not ExcluiResultado then
    begin
      QrShapeRodape.Enabled := true;
      QRSResult.Enabled := true;
      QrLabel10.Enabled := true;
      frmCCparceiro.ApronteResultado(-1);
      QRSResult.Items.Clear;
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
            QRSResult.Items.add(tlinha);
      end;
    end;
  end;
end;

procedure TFrmQrCCParc.QuickRep1NeedData(Sender: TObject;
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

procedure TFrmQrCCParc.QRStringsBeforePrint(Sender: TQRCustomBand;
  var PrintBand: Boolean);
begin

//if copy(UPPER(QRStrings),11,15) = 'VENDA P/CRÉDITO C/CORRENTE'
if copy(QRExpr3.Value.strResult,1,26) = 'VENDA P/CRÉDITO C/CORRENTE' then
   QRStrings.Font.Style := [fsBold]
else
   QRStrings.Font.Style := [];


end;

procedure TFrmQrCCParc.QRSDinheiroBeforePrint(Sender: TQRCustomBand;
  var PrintBand: Boolean);
begin
if copy(QRExpr7.Value.strResult,1,19) = 'S/CREDITO VENDA DE' then
   QRStrings.Font.Style := [fsBold]
else
   QRStrings.Font.Style := [];


end;

procedure TFrmQrCCParc.FormCreate(Sender: TObject);
begin
 ExcluiREsultado := true;
end;

procedure TFrmQrCCParc.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin

 Action := CAFREE;
end;
{$else}
implementation
{$endif}

end.
