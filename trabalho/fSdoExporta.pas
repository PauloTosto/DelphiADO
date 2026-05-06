unit fSdoExporta;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Mask, grids,funcoes_conversao,
    QuickRpt,QRCtrls, QRextra,
    printers, NumEdit, FileCtrl;//, RpDefine, RpBase, RpSystem, RpRave; //, funcoesFiltro,  funcoesPesq;
   //
type
  TFrmSdoExporta = class(TForm)
    cbBancos: TComboBox;
    Label1: TLabel;
    Button1: TButton;
    Button2: TButton;
    Label2: TLabel;
    DriveComboBox1: TDriveComboBox;
    DirectoryListBox1: TDirectoryListBox;
    Button3: TButton;
    {$ifndef QR}
      procedure Button1Click(Sender: TObject);//linkar
    {$endif}

    procedure FormCreate(Sender: TObject);
  private
    { Private declarations }
  public
    sgCheque : TStringGrid;
    par : Boolean;
    { Public declarations }
  end;
TControleImp = class(TObject)
  imprimiu : char;
  ncontrole : integer;
end;
 TRegistroFin = class(TObject)
  data    : string;
  forn    : string;
  valor   : double;
  hist    : string;
  doc     : string;
  doc_fisc     : string;
  ctafinan : string;
  ListBMark   : TList;
  impcheque : char;
end;


var
  FrmSdoExporta: TFrmSdoExporta;

implementation

uses fqrInforme,fqrImpCheq, fimpcheque;
//uses fqrImpCheq, fimpcheque;
{$R *.DFM}

{$ifndef QR}
procedure TFrmSdoExporta.Button1Click(Sender: TObject);
function DataExtendida(tdata:TDate):string;
const meses : array[1..12] of PChar = ('Janeiro   ','Fevereiro ',
             'Março     ','Abril     ',
             'Maio      ','Junho     ','Julho     ','Agosto    ',
             'Setembro  ','Outubro   ','Novembro  ','Dezembro  ');
var
tdia : string;
Ano,Mes,Dia: word;

begin
 DecodeDate(tdata,Ano,Mes,Dia);
// meses :=
 tdia := inttostr(integer(dia));
 if length(tdia) = 1 then
     tdia := ' '+inttostr(integer(dia));
 result := tdia + meses[integer(mes)]+
             inttostr(integer(Ano));
end;

var
i,j : integer;
tcampo, tlinha : string;
mselecao : TGridRect;
inicheque, fimcheque : longint;
resp : word;
objimp : TControleimp;
left_pixels, top_pixels : double;
nvezes : integer;
//ap : TQRPrinter;
objReg : TRegistroFin;
cpmf : double;
begin


Application.CreateForm(TfrmQRInforme,frmQRInforme);

{ap := TQRPrinter.create;
with ap do
begin
end;
 }




resp := mrOk;
frmQrInforme.QRStringsBand1.Items.Clear;
mSelecao := sgCheque.Selection;  // linhas selecionadas



for i := 1 to sgCheque.RowCount - 1 do
begin
    if (mSelecao.Top > i) then
        continue;
    if (mSelecao.Bottom < i) then
        break;
    if par then
       if frac(i/2) <> 0 then
          continue;


    if sgCheque.Objects[1,i] = nil then break;
    tlinha := '';
    tcampo := '';
    objReg := TRegistroFin(sgCheque.Objects[1,i]);
    if objReg.Valor = 0 then
       continue;
    if objReg.ctafinan = '' then
       continue;

    tcampo := objReg.forn;
    tcampo := trim(tcampo);
    while (length(tcampo) <  40 ) do
         tcampo := tcampo + ' ';

    tcampo := tcampo + 'c/c n.:'+ objReg.ctafinan;
    while (length(tcampo) < 58) do
        tcampo := tcampo + ' ';
    tlinha := tlinha + tcampo;
    // fim da 1.linha

    tcampo := '';
    tcampo := tcampo + 'Credito R$:'+CompleteString(Canvas,floattostrf(objReg.Valor,ffnumber,10,2),12,false); //SgCheque.Cells[2,i];
    tcampo := trim(tcampo);
 //   tcampo := '('+tcampo+')';
    while (length(tcampo) < 22) do
        tcampo := tcampo + ' ';
    tlinha := tlinha + tcampo;

    tcampo := '';
    cpmf := ptRound(objReg.Valor* 0.0038,2);
    tcampo := tcampo + 'CPMF R$:'+CompleteString(Canvas,floattostrf(cpmf,ffnumber,6,2),12,false); //SgCheque.Cells[2,i];
    tcampo := trim(tcampo);
    tcampo := '('+tcampo+')';
    while (length(tcampo) < 18) do
        tcampo := tcampo + ' ';
    tlinha := tlinha + tcampo;

    tcampo := '';
    tcampo := tcampo + 'Líquido R$:'+CompleteString(Canvas,floattostrf((objReg.Valor-cpmf),ffnumber,10,2),12,false); //SgCheque.Cells[2,i];
    tcampo := trim(tcampo);
  //  tcampo := '('+tcampo+')';
    while (length(tcampo) < 28) do
        tcampo := tcampo + ' ';
    tlinha := tlinha + tcampo;


  //  tlinha := tlinha + tcampo;
   { tcampo := ValorLiteral(floattostrf(objReg.Valor,ffnumber,12,2));
    with posicione(tcampo,80,50) as TStringList do
    begin
        for j := 0 to count - 1  do
           tlinha := tlinha + uppercase(Strings[j]);
    end;}
   // tcampo := DataExtendida(strtoDate(objReg.data));
   // tlinha := tlinha + tcampo;

    if trim(tlinha) <> '' then
    begin
       frmQrInforme.QRStringsBand1.Items.AddObject(tlinha,objImp);
    end;

end;



//if resp = mrCancel then exit;

    //{frmQrInforme.QRExprValor.Expression := 'Copy(QrStringsCheque,1,12)';
   // frmQrInforme.QRExprtTit.Expression  := 'Copy(QrStringsCheque,13,40)';
   // frmQrInforme.QRExprExt1.Expression  := 'Copy(QrStringsCheque,1,80)';
   // frmQrInforme.QRExprExt2.Expression  := 'Copy(QrStringsCheque,81,80)';
   { frmQrInforme.QRExprLocalDia.Expression := 'Copy(QrStringsCheque,183,2)';
    frmQrInforme.QRExprLocalMes.Expression := 'Copy(QrStringsCheque,185,10)';
    frmQrInforme.QRExprLocalAno.Expression := 'Copy(QrStringsCheque,195,4)';}


{frmQrInforme.QuickRep1.Page.Units := MM;
frmQrInforme.QuickRep1.Page.PaperSize := Custom;
frmQrInforme.QuickRep1.Page.BottomMargin := 0;
frmQrInforme.QuickRep1.Page.LeftMargin := 0;
frmQrInforme.QuickRep1.Page.RightMargin := 0;
frmQrInforme.QuickRep1.Page.TopMargin := 0;
//frmQrInforme.QuickRep1.Page.Length :=(7 * 76.25);
//frmQrInforme.QuickRep1.Page.Width  := 179;
      // pixels por MM
//TOP_pixels := (frmQrInforme.QRStringsCheque.Height / 76.25);
//LEFT_pixels := (frmQrInforme.QuickRep1.width / (frmQrInforme.QuickRep1.Page.Width - frmQrInforme.QuickRep1.Page.LeftMargin));



{ with frmQRInforme.QRExprExt1 do
 begin
    left := 5;//trunc( 5 * left_pixels);
    top  := 5;//trunc( 15 * Top_pixels);
 end;
 with frmQRInforme.QRExprExt2 do
 begin
    left := trunc( 5 * left_pixels);
     top  := trunc( (15 + 6) * Top_pixels);
 end;
 }



 frmQRInforme.QuickRep1.Page.TopMargin := 5;


frmQRInforme.QuickRep1.Preview;




frmQRInforme.Destroy;



end;
{$endif}
procedure TFrmSdoExporta.FormCreate(Sender: TObject);
begin
     cbBancos.ItemIndex := 0;
     par := false;
end;

end.
